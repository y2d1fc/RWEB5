VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmLASImport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "SWC LAS Import"
   ClientHeight    =   7680
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11685
   ControlBox      =   0   'False
   HelpContextID   =   7
   Icon            =   "frmLASImport.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7680
   ScaleWidth      =   11685
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdGenerate 
      Caption         =   "Generate Preview"
      Enabled         =   0   'False
      Height          =   375
      Left            =   7320
      TabIndex        =   9
      Top             =   7170
      Width           =   1545
   End
   Begin VB.Frame Frame1 
      Caption         =   "Import Data Preview"
      Height          =   3555
      Left            =   90
      TabIndex        =   7
      Top             =   3420
      Width           =   11475
      Begin TrueDBGrid80.TDBGrid dbgLASImportPreview 
         Height          =   3135
         Left            =   120
         OleObjectBlob   =   "frmLASImport.frx":000C
         TabIndex        =   8
         Top             =   270
         Width           =   11205
      End
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "Finish"
      Enabled         =   0   'False
      Height          =   375
      Left            =   8970
      TabIndex        =   4
      Top             =   7170
      Width           =   1215
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   10350
      TabIndex        =   3
      Top             =   7170
      Width           =   1215
   End
   Begin TrueDBGrid80.TDBGrid dbgLASImport 
      Height          =   2325
      Left            =   90
      OleObjectBlob   =   "frmLASImport.frx":51A5
      TabIndex        =   1
      Top             =   600
      Width           =   11415
   End
   Begin VB.CommandButton cmdSelectFile 
      Caption         =   "Select LAS File"
      Height          =   375
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   2595
   End
   Begin MSComDlg.CommonDialog dlgLASSelect 
      Left            =   4350
      Top             =   90
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin TrueDBGrid80.TDBDropDown tdbddLASCurve 
      Height          =   2535
      Left            =   300
      OleObjectBlob   =   "frmLASImport.frx":A7EF
      TabIndex        =   2
      Top             =   990
      Width           =   8265
   End
   Begin VB.Label lblProcessLine 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0C000&
      Height          =   285
      Left            =   10470
      TabIndex        =   6
      Top             =   3000
      Width           =   1065
   End
   Begin VB.Label lblProcess 
      Caption         =   "Lines Processed"
      Height          =   195
      Left            =   9180
      TabIndex        =   5
      Top             =   3030
      Width           =   1200
   End
End
Attribute VB_Name = "frmLASImport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 7
Option Explicit

Dim sLASFile As String
Dim sTempLASFile As String

Dim cu As PDSIUOM.UOM

Public AllOK As Boolean
Public PlotItem As Integer
Public PlotItemName As String
Public DepthUnit As String

Public sColumnNames As String
Public sColumnNameDescriptions As String

Private xLAS As XArrayDB
Private xLASImport As XArrayDB

Private xLASImportPreview As XArrayDB

Private iStage As Integer
Private sColNames() As String
Private sColDesc() As String
Private iArrCnt As Integer

Private LASVersion As Single
Private LASDelim As String


Private Sub CancelButton_Click()
   AllOK = False
   Unload Me
End Sub


Private Sub cmdGenerate_Click()
Dim bCurveDataSelected As Boolean
Dim iRow As Long
Dim oColumn As TrueDBGrid80.Column
Dim nImportFields As Long
Dim sFieldToUpdate As String
Dim oRSLAS As ADODB.Recordset
Dim lRet As Long

   bCurveDataSelected = False
   For iRow = 0 To xLASImport.UpperBound(1)
      If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
         bCurveDataSelected = True
         Exit For
      End If
   Next
   
   If Not bCurveDataSelected Then
      MsgBox "No information has been selected to import.", vbExclamation
      Exit Sub
   End If

   OKButton.Enabled = False
   cmdGenerate.Enabled = False
   CancelButton.Enabled = False
   cmdSelectFile.Enabled = False
   MakeReadOnly True, True

   'Build Preview Grid
   '===================
   dbgLASImportPreview.AnchorRightColumn = False
   dbgLASImportPreview.AllowAddNew = False
   dbgLASImportPreview.AllowUpdate = False
   dbgLASImportPreview.AllowDelete = True
   dbgLASImportPreview.RecordSelectors = True
   dbgLASImportPreview.AllowRowSelect = True
   
   Do While dbgLASImportPreview.Columns.Count > 4
      dbgLASImportPreview.Columns.Remove (dbgLASImportPreview.Columns.Count - 1) '4
   Loop
   dbgLASImportPreview.Columns(1).Caption = "Shot Number"
   dbgLASImportPreview.Columns(2).Caption = "SWC Number"
   dbgLASImportPreview.Columns(3).Caption = "SWC Depth (" & cu.Label("SWC_Shot_Table", "SWC_Depth") & ")"
   
   Set oRSLAS = New ADODB.Recordset
   oRSLAS.Fields.Append "Depth", adDouble
   
   nImportFields = 0
   For iRow = 0 To xLASImport.UpperBound(1)
      If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
         nImportFields = nImportFields + 1
         sFieldToUpdate = dbgLASImport.Columns(0).CellValue(dbgLASImport.RowBookmark(iRow)) 'xLASImport.Value(iRow, 0)
         Set oColumn = dbgLASImportPreview.Columns.Add(3 + nImportFields)
         oColumn.Caption = dbgLASImport.Columns(1).CellValue(dbgLASImport.RowBookmark(iRow)) 'sColDesc(1)
         oColumn.DataField = sFieldToUpdate 'sColNames(1)
         oColumn.Visible = True
         oColumn.Locked = True
         oRSLAS.Fields.Append sFieldToUpdate, adVarChar, 30
      End If
   Next iRow
   
   Set oColumn = dbgLASImportPreview.Columns.Add(dbgLASImportPreview.Columns.Count)
   oColumn.Caption = "UpdateDepth"
   oColumn.Visible = False 'True
   oColumn.Locked = True
   
   Set xLASImportPreview = New XArrayDB
   xLASImportPreview.ReDim 0, 0, 0, 3 + nImportFields + 1   '+1 for UpdateDepth
   Do While xLASImportPreview.Count(1) > 0
      iRow = xLASImportPreview.DeleteRows(0)
   Loop
   dbgLASImportPreview.Array = xLASImportPreview
   dbgLASImportPreview.Rebind
   
   sTempLASFile = String$(500, Chr$(0))
   'lRet = GetTempFileName(App.Path & Chr$(0), "Imp" & Chr$(0), 0, sTempLASFile)
   lRet = GetTempFileName(sLocalPath & Chr$(0), "Imp" & Chr$(0), 0, sTempLASFile)
   If lRet <> 0 Then
      sTempLASFile = Left$(sTempLASFile, InStr(1, sTempLASFile, Chr$(0)) - 1)
   Else
      sTempLASFile = ""
   End If
   oRSLAS.Open
   
   On Error Resume Next
   Kill sTempLASFile
   If Err.Number <> 0 Then
      Err.Clear
   End If
   On Error GoTo 0
   
   oRSLAS.Save sTempLASFile, adPersistADTG
   oRSLAS.Close
   ReleaseObject oRSLAS
   
   
   
   'Set oColumn = dbgLASImportPreview.Columns.Add(5)
   'oColumn.Visible = True
   'oColumn.Caption = sColDesc(2)
   'oColumn.DataField = sColNames(2)
   
   'Set oColumn = dbgLASImportPreview.Columns.Add(6)
   'oColumn.Visible = True
   'oColumn.Caption = sColDesc(3)
   'oColumn.DataField = sColNames(3)
   
   'dbgLASImportPreview.Columns(4).Caption = sColNames(1)
   'dbgLASImportPreview.Columns(5).Caption = sColNames(2)
   'dbgLASImportPreview.Columns(6).Caption = sColNames(3)
   
  
   LoadCurveData
   
   On Error Resume Next
   Kill sTempLASFile
   If Err.Number <> 0 Then
      Err.Clear
   End If
   On Error GoTo 0
   
   'If iStage = 3 Then
      iStage = 4
      OKButton.Caption = "Finish"
   'End If
   
   Screen.MousePointer = vbDefault
   DoEvents
   RWEB_Close
   
   OKButton.Enabled = True
   cmdGenerate.Enabled = True
   CancelButton.Enabled = True
   cmdSelectFile.Enabled = True
   MakeReadOnly False, False
   
   'MsgBox "SWC data import preview has been generated.", vbInformation
End Sub


Private Sub cmdSelectFile_Click()
   dlgLASSelect.FileName = ""
   dlgLASSelect.Filter = "LAS (*.las)|*.las"
   dlgLASSelect.ShowOpen
   
   sLASFile = dlgLASSelect.FileName
   
   If sLASFile = "" Then
      Exit Sub
   End If

   lblProcessLine.Caption = "0"
   
   iStage = 3
   'OKButton.Caption = "Generate Preview"
   
   Init_LASImportSelection
   Init_LASImportPreview
   
   MakeReadOnly True, True
   
   
   ProcessLASFile
   
   If LASVersion = 2 Or LASVersion = 3 Then
      OKButton.Enabled = False
      cmdGenerate.Enabled = True
      
      MakeReadOnly False, True
   Else
      Init_LASImportSelection
      dbgLASImport.Splits(0).Columns(2).Visible = False
      dbgLASImport.Splits(0).Columns(3).Visible = False
      dbgLASImport.Splits(0).Columns(4).Visible = False
      
      dbgLASImport.Refresh
      MsgBox "Unrecognized LAS file format.", vbCritical
      dbgLASImport.Refresh
      
   End If
End Sub


Private Sub MakeReadOnly(ByVal bSelectReadOnly As Boolean, ByVal bPreviewReadOnly As Boolean)
   dbgLASImportPreview.AllowColSelect = False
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
   
   If bPreviewReadOnly Then
      dbgLASImportPreview.MarqueeStyle = dbgNoMarquee
      dbgLASImportPreview.HeadingStyle.ForeColor = vbGrayText
      dbgLASImportPreview.Style.ForeColor = vbGrayText
      'dbgLASImportPreview.Refresh
      dbgLASImportPreview.Enabled = False
   Else
      dbgLASImportPreview.MarqueeStyle = dbgHighlightRow
      dbgLASImportPreview.HeadingStyle.ForeColor = vbButtonText
      dbgLASImportPreview.Style.ForeColor = vbWindowText
      'dbgLASImportPreview.Refresh
      dbgLASImportPreview.Enabled = True
   End If
   
End Sub


Private Sub LoadCurveData()
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream

Dim bInAsciiLog As Boolean
Dim bInVersion As Boolean
Dim bInCommand As Boolean
Dim bInComment As Boolean
Dim bInParameter As Boolean
Dim bInCurve As Boolean

Dim sTxt As String
Dim sDelim As String

Dim sDepth As Single
Dim sGammaRay As Single

Dim iOfs As Integer
Dim iStart As Integer

Dim iPlotValue As Integer
Dim iLoop As Long
Dim bNoPlotData As Boolean
Dim dConvFactor As Double
Dim sPlotItemName As String

Dim sSQL As String
Dim rs As ADODB.Recordset
Dim sngDepth As Single
Dim bFoundRec As Boolean

Dim iRow As Long
Dim sFieldToUpdate As String
Dim sDataTxt As String
Dim iCurveValue As Integer
Dim sngFieldData As Single
   
Dim nPreviewRow As Long
Dim nPreviewCol As Long
   
Dim nLines As Long

Dim sngMinDepth As Single
Dim sngMaxDepth As Single
Dim oRSLAS As ADODB.Recordset
Dim sSWCAuto As String
Dim frmMatch As frmLASImportMatch


   SaveTempCurveData
   
   'Set oRSLAS = New ADODB.Recordset
   'oRSLAS.Open sTempLASFile
   
''   LASDelim = UCase(LASDelim)
''   sDelim = " "
''
''   If UCase(LASDelim) = "COMMA" Then
''      sDelim = ","
''   ElseIf UCase(LASDelim) = "TAB" Then
''      sDelim = vbTab
''   ElseIf UCase(LASDelim) = "SPACE" Then
''      sDelim = " "
''   End If
   
   Set cu = New PDSIUOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load cu.ConnectionString, Cur_DisplayUnit

''   iPlotValue = 2
   
   '4
   
Screen.MousePointer = vbHourglass
DoEvents

''   sSQL = "SELECT MIN(SWC_Depth) AS MinSWC_Depth, MAX(SWC_Depth) AS MaxSWC_Depth "
''   sSQL = sSQL & " FROM SWC_Shot_Table "
''   sSQL = sSQL & " WHERE WRAuto = " & SqlChar(frmSWCMain.lCurrentLoggingRun)
''   Set rs = New ADODB.Recordset
''   RWEB_Open
''   rs.CursorLocation = adUseClient
''   rs.Open sSQL, cnRweb, adOpenDynamic, adLockReadOnly, adCmdText
''   Set rs.ActiveConnection = Nothing
''   RWEB_Close
''   If rs.State = adStateOpen Then
''      If Not rs.EOF Then
''         If Not IsNull(rs.Fields("MinSWC_Depth").Value) Then
''            sngMinDepth = CU.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("MinSWC_Depth").Value)
''         End If
''         If Not IsNull(rs.Fields("MaxSWC_Depth").Value) Then
''            sngMaxDepth = CU.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("MaxSWC_Depth").Value)
''         End If
''      End If
''   End If
   
   
   'sSQL = "SELECT SWCAuto,Shot_Number,SWC_Number,CONVERT(NUMERIC(12,3),SWC_Depth) SWC_Depth "
   sSQL = "SELECT SWCAuto,Shot_Number,SWC_Number,SWC_Depth "
   For iRow = 0 To xLASImport.UpperBound(1)
      If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
         sFieldToUpdate = dbgLASImport.Columns(0).CellValue(dbgLASImport.RowBookmark(iRow)) 'xLASImport.Value(iRow, 0)
         sSQL = sSQL & "," & sFieldToUpdate
      End If
   Next iRow
   sSQL = sSQL & " FROM SWC_Shot_Table "
   sSQL = sSQL & " WHERE WRAuto = " & SqlChar(frmSWCMain.lCurrentLoggingRun)
   sSQL = sSQL & " ORDER BY SWC_Number "
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.CursorLocation = adUseClient
   rs.Open sSQL, cnRweb, adOpenDynamic, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   '1m = 3.28083989501312 ft

'    dConvFactor = 1
'
'   'Metre -> Feet
'   If UCase(Left$(cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "F" Then
'      If UCase(Left$(sDepthUnit, 1)) = "M" Then
'         dConvFactor = CDbl(3.28083989501312)
'      End If
'   End If
'
'   'Feet -> Metre
'   If UCase(Left$(cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "M" Then
'      If UCase(Left$(sDepthUnit, 1)) = "F" Then
'         dConvFactor = 1 / CDbl(3.28083989501312)
'      End If
'   End If
   
   Set oRSLAS = New ADODB.Recordset
   oRSLAS.Open sTempLASFile
   oRSLAS.Sort = "Depth ASC"

   If oRSLAS.State = adStateOpen Then
      If Not oRSLAS.EOF Then
   'rs.MoveFirst
   Do While Not rs.EOF
      sDepth = Format(cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("SWC_Depth").Value), "0.000")
      
      
               bFoundRec = False
               'sDepth = CU.storeY("SWC_Shot_Table", "SWC_Depth", sDepth)
               'sDepth = Format(sDepth, "0.000")
               If oRSLAS.State = adStateOpen Then
                  
                  sSWCAuto = ""
                  
                  oRSLAS.MoveFirst
                  oRSLAS.Find "Depth=" & Format(sDepth, "0.000")
                  
                  
                  If Not (oRSLAS.BOF Or oRSLAS.EOF) Then
                  
                  'Do While Not rs.EOF
                  '   If Not IsNull(rs.Fields("SWC_Depth").Value) Then
                  '      'sngDepth = cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("SWC_Depth").Value)
                  '      sngDepth = rs.Fields("SWC_Depth").Value
                  '   Else
                  '      sngDepth = 0
                  '   End If
                  '   If sngDepth = sDepth Then
                     bFoundRec = True
                  
                     xLASImportPreview.ReDim 0, xLASImportPreview.UpperBound(1) + 1, 0, xLASImportPreview.UpperBound(2) '6 '3 + iArrCnt
                     nPreviewRow = xLASImportPreview.UpperBound(1)
                     
                     
                     xLASImportPreview.Value(nPreviewRow, 0) = rs.Fields("SWCAuto").Value
                     xLASImportPreview.Value(nPreviewRow, 1) = rs.Fields("Shot_Number").Value
                     xLASImportPreview.Value(nPreviewRow, 2) = rs.Fields("SWC_Number").Value
                     xLASImportPreview.Value(nPreviewRow, 3) = Format(cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("SWC_Depth").Value), "0.0")
                     xLASImportPreview.Value(nPreviewRow, xLASImportPreview.UpperBound(2)) = 0  'Don't UpdateDepth
                  
                  '
                     For iRow = 0 To xLASImport.UpperBound(1)
                        If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
                           sFieldToUpdate = dbgLASImport.Columns(0).CellValue(dbgLASImport.RowBookmark(iRow)) 'xLASImport.Value(iRow, 0)
                           'iCurveValue = dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow))  'xLASImport.Value(iRow, 2)
                              
                           sngFieldData = oRSLAS.Fields(sFieldToUpdate).Value
                              
                           'Put in preview grid
                           For nPreviewCol = 0 To dbgLASImportPreview.Columns.Count
                              If dbgLASImportPreview.Columns(nPreviewCol).DataField = sFieldToUpdate Then
                                 xLASImportPreview.Value(nPreviewRow, nPreviewCol) = sngFieldData
                                 Exit For
                              End If
                           Next nPreviewCol
                        End If
                     Next iRow
                  '      Exit Do
                  '   End If
                  '   rs.MoveNext
                  'Loop
                  Else
                     'MsgBox "Can't find matching depth record", vbInformation
                     Set frmMatch = New frmLASImportMatch
                     frmMatch.sngDepth = sDepth
                     
                     oRSLAS.MoveFirst
                     oRSLAS.Find "Depth>" & Format(sDepth, "0.000")
                     If Not oRSLAS.EOF Then
                        frmMatch.sngDepthBelow = oRSLAS.Fields("Depth").Value
                     Else
                        frmMatch.sngDepthBelow = CSng(-999)
                     End If
                                                            
                     'oRSLAS.Sort = "Depth ASC"
                     oRSLAS.MoveLast
                     oRSLAS.Find "Depth<" & Format(sDepth, "0.000"), , adSearchBackward
                     If Not oRSLAS.BOF Then
                        frmMatch.sngDepthAbove = oRSLAS.Fields("Depth").Value
                     Else
                        frmMatch.sngDepthAbove = CSng(-999)
                     End If
                     
                     Screen.MousePointer = vbDefault
                     Me.MousePointer = vbHourglass
                     
                     frmMatch.Show vbModal, Me
                     
                     Me.MousePointer = vbDefault
                     Screen.MousePointer = vbHourglass
                     
                     If frmMatch.bOK Then
                        If frmMatch.bDepthAbove = True Then
                           sDepth = frmMatch.sngDepthAbove
                        Else
                           sDepth = frmMatch.sngDepthBelow
                        End If
                        oRSLAS.MoveFirst
                        oRSLAS.Find "Depth=" & sDepth 'frmMatch.sngDepthAbove
                        If Not (oRSLAS.BOF Or oRSLAS.EOF) Then
                           bFoundRec = True
                        
                           xLASImportPreview.ReDim 0, xLASImportPreview.UpperBound(1) + 1, 0, xLASImportPreview.UpperBound(2) '6 '3 + iArrCnt
                           nPreviewRow = xLASImportPreview.UpperBound(1)
                           
                           
                           xLASImportPreview.Value(nPreviewRow, 0) = rs.Fields("SWCAuto").Value
                           xLASImportPreview.Value(nPreviewRow, 1) = rs.Fields("Shot_Number").Value
                           xLASImportPreview.Value(nPreviewRow, 2) = rs.Fields("SWC_Number").Value
                           xLASImportPreview.Value(nPreviewRow, 3) = Format(cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("SWC_Depth").Value), "0.0")
                           'xLASImportPreview.Value(nPreviewRow, 3) = Format(sDepth, "0.000") 'frmMatch.sngDepthAbove
                           xLASImportPreview.Value(nPreviewRow, xLASImportPreview.UpperBound(2)) = 1  'UpdateDepth
                           
                           
                           For iRow = 0 To xLASImport.UpperBound(1)
                              If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
                                 sFieldToUpdate = dbgLASImport.Columns(0).CellValue(dbgLASImport.RowBookmark(iRow)) 'xLASImport.Value(iRow, 0)
                                 'iCurveValue = dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow))  'xLASImport.Value(iRow, 2)
                                    
                                 sngFieldData = oRSLAS.Fields(sFieldToUpdate).Value
                                    
                                 'Put in preview grid
                                 For nPreviewCol = 0 To dbgLASImportPreview.Columns.Count
                                    If dbgLASImportPreview.Columns(nPreviewCol).DataField = sFieldToUpdate Then
                                       xLASImportPreview.Value(nPreviewRow, nPreviewCol) = sngFieldData
                                       Exit For
                                    End If
                                 Next nPreviewCol
                              End If
                           Next iRow
                        End If
                     End If

                  End If
               End If
      
      
      rs.MoveNext
   Loop
   
      End If
   End If
   
'                  For iRow = 0 To xLASImport.UpperBound(1)
'                     If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
'                        sFieldToUpdate = dbgLASImport.Columns(0).CellValue(dbgLASImport.RowBookmark(iRow)) 'xLASImport.Value(iRow, 0)
'                        iCurveValue = dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow))  'xLASImport.Value(iRow, 2)
                           
'                           'Put in preview grid
'                           For nPreviewCol = 0 To dbgLASImportPreview.Columns.Count
'                              If dbgLASImportPreview.Columns(nPreviewCol).DataField = sFieldToUpdate Then
'                                 xLASImportPreview.Value(nPreviewRow, nPreviewCol) = sngFieldData
'                                 Exit For
'                              End If
'                           Next nPreviewCol
'                        End If
'                     End If
'                  Next iRow
   
   dbgLASImportPreview.Rebind
   dbgLASImportPreview.Refresh
   
dbgLASImportPreview.Enabled = True

Screen.MousePointer = vbDefault
DoEvents
RWEB_Close
   
Exit Sub

   Set oFS = New Scripting.FileSystemObject
   Set oTS = oFS.OpenTextFile(sLASFile, ForReading)
   
   'If Not oTS.AtEndOfStream Then
   '   sTxt = oTS.ReadLine
   'End If
   
   Do While Not oTS.AtEndOfStream
      nLines = oTS.Line
      lblProcessLine.Caption = Format$(nLines)
      lblProcessLine.Refresh
      
      sTxt = oTS.ReadLine
      
      DoEvents
      
      bInComment = (Left$(sTxt, 1) = "#")
      bInCommand = (Left$(sTxt, 1) = "~")
      
      If bInCommand Then

         If Left$(sTxt, 2) = "~A" Then
            bInAsciiLog = True
            bInVersion = False
            bInParameter = False
            bInCurve = False
         ElseIf Left$(sTxt, 2) = "~V" Then
            bInVersion = True
            bInAsciiLog = False
            bInParameter = False
            bInCurve = False
         ElseIf Left$(sTxt, 2) = "~P" Then
            bInParameter = True
            bInVersion = False
            bInAsciiLog = False
            bInCurve = False
         ElseIf Left$(sTxt, 2) = "~C" Then
            bInCurve = True
            bInVersion = False
            bInAsciiLog = False
            bInParameter = False
         Else
            bInCurve = False
            bInVersion = False
            bInAsciiLog = False
            bInParameter = False
         End If
      End If
   
      If Not bInCommand Then
         If bInComment Then
'            Debug.Print sTxt
         End If
         
         If bInVersion Then
'            Debug.Print sTxt
         End If
         
         If bInParameter Then
'            Debug.Print sTxt
         End If
         
         If bInCurve Then
'            Debug.Print sTxt
         End If
         
         If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
            'Stop
            'find first field - DEPTH
            iStart = 1
            iOfs = InStr(iStart, sTxt, sDelim)
            Do While iOfs = iStart
               iStart = iStart + 1
               iOfs = InStr(iStart, sTxt, sDelim)
            Loop
            
            sDepth = Val(Left$(sTxt, iOfs - 1))
            
            If sDepth >= sngMinDepth And sDepth <= sngMaxDepth Then
               
               sTxt = Mid$(sTxt, iOfs + 1)
               
               'sDepth = (sDepth * dConvFactor) - dRTElevation
               
               bFoundRec = False
               sDepth = cu.storeY("SWC_Shot_Table", "SWC_Depth", sDepth)
               sDepth = Format(sDepth, "0.000")
               If rs.State = adStateOpen Then
                  
                  rs.MoveFirst
                  rs.Find "SWC_Depth=" & sDepth
                  
                  If Not (rs.BOF Or rs.EOF) Then
                  'Do While Not rs.EOF
                  '   If Not IsNull(rs.Fields("SWC_Depth").Value) Then
                  '      'sngDepth = cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("SWC_Depth").Value)
                  '      sngDepth = rs.Fields("SWC_Depth").Value
                  '   Else
                  '      sngDepth = 0
                  '   End If
                  '   If sngDepth = sDepth Then
                        bFoundRec = True
                  '
                        xLASImportPreview.ReDim 0, xLASImportPreview.UpperBound(1) + 1, 0, xLASImportPreview.UpperBound(2) '6 '3 + iArrCnt
                        nPreviewRow = xLASImportPreview.UpperBound(1)
                  '      Exit Do
                  '   End If
                  '   rs.MoveNext
                  'Loop
                  End If
               End If
   
               If bFoundRec Then
               
                  xLASImportPreview.Value(nPreviewRow, 0) = rs.Fields("SWCAuto").Value
                  xLASImportPreview.Value(nPreviewRow, 1) = rs.Fields("Shot_Number").Value
                  xLASImportPreview.Value(nPreviewRow, 2) = rs.Fields("SWC_Number").Value
                  xLASImportPreview.Value(nPreviewRow, 3) = Format(cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("SWC_Depth").Value), "0.0")
                  
                  For iRow = 0 To xLASImport.UpperBound(1)
                     If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
                        sFieldToUpdate = dbgLASImport.Columns(0).CellValue(dbgLASImport.RowBookmark(iRow)) 'xLASImport.Value(iRow, 0)
                        iCurveValue = dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow))  'xLASImport.Value(iRow, 2)
                        
                        sDataTxt = sTxt
                                 
                        bNoPlotData = False
                     
                        'Skip to plot data
                        For iLoop = 2 To (iCurveValue - 1)
                           iStart = 1
                           iOfs = InStr(iStart, sDataTxt, sDelim)
                           Do While iOfs = iStart And iOfs <> 0
                              iStart = iStart + 1
                              iOfs = InStr(iStart, sDataTxt, sDelim)
                           Loop
                           If iOfs <> 0 Then
                              sDataTxt = Mid$(sDataTxt, iOfs + 1)
                           Else
                              bNoPlotData = True
                              Exit For
                           End If
                        Next
                     
                        'Should now be at plot data
                        If Not bNoPlotData Or (iLoop = iCurveValue) Then
                           iStart = 1
                           iOfs = InStr(iStart, sDataTxt, sDelim)
                           Do While iOfs = iStart And iOfs <> 0
                              iStart = iStart + 1
                              iOfs = InStr(iStart, sDataTxt, sDelim)
                           Loop
                           If iOfs <> 0 Then
                              sngFieldData = Val(Left$(sDataTxt, iOfs - 1))
                              sDataTxt = Mid$(sDataTxt, iOfs + 1)
                           Else
                              sngFieldData = Val(sDataTxt)
                           End If
                              
                           'oSeries.SeriesPoints.Add sGammaRay, sDepth
                           'rs.Fields(sFieldToUpdate).Value = cu.storeY("SWC_Shot_Table", sFieldToUpdate, sngFieldData)
                           
                           'Put in preview grid
                           For nPreviewCol = 0 To dbgLASImportPreview.Columns.Count
                              If dbgLASImportPreview.Columns(nPreviewCol).DataField = sFieldToUpdate Then
                                 xLASImportPreview.Value(nPreviewRow, nPreviewCol) = sngFieldData
                                 Exit For
                              End If
                           Next nPreviewCol
                        End If
                     End If
                  Next iRow
                  
                  dbgLASImportPreview.Rebind
                  dbgLASImportPreview.Refresh
                  
                  'rs.Update
                  
                  
               End If
               
               
            End If   'DepthCheck

         End If   'If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
      End If
   
   Loop
   
   dbgLASImportPreview.Enabled = True
   
   Screen.MousePointer = vbDefault
   DoEvents
   RWEB_Close
   
End Sub


Private Sub ProcessLASFile()
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim cItems As TrueDBGrid80.ValueItem

Dim bInAsciiLog As Boolean
Dim bInVersion As Boolean
Dim bInCommand As Boolean
Dim bInComment As Boolean
Dim bInParameter As Boolean
Dim bInCurve As Boolean
Dim bInWell As Boolean

Dim sTxt As String
Dim sDepth As Single
Dim sGammaRay As Single

Dim iOfs As Integer
Dim iStart As Integer


Dim iPlotValue As Integer
Dim iLoop As Long
Dim bNoPlotData As Boolean
'Dim frmLASSelect As frmLASLogSelect
Dim CurveMNEM() As String
Dim CurveUNIT() As String
Dim CurveAPI() As String
Dim CurveDesc() As String
Dim nElements As Long
Dim sParamKey As String
Dim sParamValue

   ReDim CurveMNEM(0)
   ReDim CurveUNIT(0)
   ReDim CurveAPI(0)
   ReDim CurveDesc(0)
   
   LASVersion = 0
   LASDelim = ""
   
   nElements = 0
   
   Set oFS = New Scripting.FileSystemObject
   Set oTS = oFS.OpenTextFile(sLASFile, ForReading)
   
   'If Not oTS.AtEndOfStream Then
   '   sTxt = oTS.ReadLine
   'End If
   
   Do While Not oTS.AtEndOfStream
      sTxt = oTS.ReadLine
      
      bInComment = (Left$(sTxt, 1) = "#")
      bInCommand = (Left$(sTxt, 1) = "~")
      
      If bInCommand Then

         If Left$(sTxt, 2) = "~A" Then    'Ascii Log Data Section
            bInAsciiLog = True
            bInVersion = False
            bInWell = False
            bInParameter = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~V" Then    'Version
            bInVersion = True
            bInWell = False
            bInAsciiLog = False
            bInParameter = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~W" Then    'Well
            bInWell = True
            bInVersion = False
            bInAsciiLog = False
            bInParameter = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~P" Then    'Parameters
            bInParameter = True
            bInVersion = False
            bInWell = False
            bInAsciiLog = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~C" Then    'Curve Information
            bInCurve = True
            bInVersion = False
            bInWell = False
            bInAsciiLog = False
            bInParameter = False
         End If
      End If
   
      If Not bInCommand Then
         If bInComment Then
'            Debug.Print sTxt
         End If
         
         If bInVersion Then
            If Not bInComment Then
               'Debug.Print sTxt
               iStart = 1
               iOfs = InStr(iStart, sTxt, ".")
               If iOfs > 0 Then
                  sParamKey = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                  sTxt = Mid$(sTxt, iOfs + 1)
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ":")
                  If iOfs > 0 Then
                     sParamValue = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                  Else
                     sParamValue = Trim$(sTxt)
                  End If
                  
                  If UCase(sParamKey) = "VERS" Then
                     On Error Resume Next
                     LASVersion = Val(sParamValue)
                     On Error GoTo 0
                  End If
                  
                  If UCase(sParamKey) = "DLM" Then
                     On Error Resume Next
                     LASDelim = sParamValue
                     On Error GoTo 0
                  End If
               End If
            End If
         End If
         
         If bInWell Then
            If Not bInComment Then
'               Debug.Print sTxt
            End If
         End If
         
         If bInParameter Then
            If Not bInComment Then
'               Debug.Print sTxt
            End If
         End If
         
         If bInCurve Then
            If Not bInComment Then
'               Debug.Print sTxt
               
               
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ".")
                  If iOfs > 0 Then
                     nElements = nElements + 1
                     ReDim Preserve CurveMNEM(nElements)
                     ReDim Preserve CurveUNIT(nElements)
                     ReDim Preserve CurveAPI(nElements)
                     ReDim Preserve CurveDesc(nElements)
                     
                     CurveMNEM(nElements) = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                     sTxt = Mid$(sTxt, iOfs + 1)
                     
                     If Left$(sTxt, 1) <> "" Then
                        iStart = 1
                        iOfs = InStr(iStart, sTxt, " ")
                        If iOfs > 0 Then
                           CurveUNIT(nElements) = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                           sTxt = Mid$(sTxt, iOfs + 1)
                        End If
                     End If
                     
                     iStart = 1
                     iOfs = InStr(iStart, sTxt, ":")
                     If iOfs > 0 Then
                        CurveDesc(nElements) = Trim$(Mid$(sTxt, iOfs + 1))
                     End If
                  End If
               
            End If
         End If
         
         If bInAsciiLog Then
            Exit Do
         End If
      Else
'         Debug.Print sTxt
      End If
   
   Loop

   If nElements > 0 Then
   
      Set xLAS = New XArrayDB
      xLAS.ReDim 0, nElements - 1, 0, 4
      
      For iLoop = 1 To nElements
         xLAS.Value(iLoop - 1, 0) = iLoop
         xLAS.Value(iLoop - 1, 1) = CurveMNEM(iLoop)
         xLAS.Value(iLoop - 1, 2) = CurveUNIT(iLoop)
         xLAS.Value(iLoop - 1, 3) = CurveAPI(iLoop)
         xLAS.Value(iLoop - 1, 4) = CurveDesc(iLoop)
      Next
      
      'dbgLASCurve.Array = xLAS
      'dbgLASCurve.Rebind
      
      tdbddLASCurve.Array = xLAS
      tdbddLASCurve.Rebind
      
      dbgLASImport.Columns(2).ValueItems.Clear
      dbgLASImport.Columns(2).ValueItems.Translate = True
      
      Set cItems = New TrueDBGrid80.ValueItem
      For iLoop = 0 To xLAS.UpperBound(1)
        cItems.DisplayValue = xLAS(iLoop, 1)
        cItems.Value = xLAS(iLoop, 0)
        dbgLASImport.Columns(2).ValueItems.Add cItems
      Next
      
      dbgLASImport.Splits(0).Columns(2).Visible = True
      dbgLASImport.Splits(0).Columns(3).Visible = True
      dbgLASImport.Splits(0).Columns(4).Visible = True
         
      dbgLASImport.AnchorRightColumn = True
         
      'OKButton.Enabled = True
      dbgLASImport.Enabled = True
   End If

End Sub


Private Sub dbgLASImport_ComboSelect(ByVal ColIndex As Integer)
Dim lValue As Long

   On Error Resume Next
   lValue = dbgLASImport.Columns(ColIndex).Value '- 1
   On Error GoTo 0
   dbgLASImport.RefetchCol (ColIndex)
   
   'dbgLASImport.Columns(ColIndex + 1).Value = xLAS(dbgLASImport.Columns(ColIndex).Value - 1, 2)
   'dbgLASImport.Columns(ColIndex + 2).Value = xLAS(dbgLASImport.Columns(ColIndex).Value - 1, 4)
   
   'dbgLASImport.Columns(ColIndex).Text = xLAS(lValue - 1, 1)
   If lValue <> 0 Then
      dbgLASImport.Columns(3).Value = xLAS(lValue - 1, 2)
      dbgLASImport.Columns(4).Value = xLAS(lValue - 1, 4)
   Else
      dbgLASImport.Columns(3).Value = ""
      dbgLASImport.Columns(4).Value = ""
   End If
   'xLASImport.Value(dbgLASImport.row, 3) = xLAS(lValue, 4)
   'dbgLASImport.Columns(ColIndex).Text = xLAS(dbgLASImport.Columns(ColIndex).Value - 1, 1) & " (" & xLAS(dbgLASImport.Columns(ColIndex).Value - 1, 2) & ")"
'   dbgLASImport.Columns(ColIndex).Text = xLAS(lValue - 1, 1) '& " (" & xLAS(lValue - 1, 2) & ")"
   'dbgLASImport.Columns(ColIndex).Text = " (" & xLAS(dbgLASImport.Columns(ColIndex).Value - 1, 2) & ")"  '& " (" & xLAS(dbgLASImport.Columns(ColIndex).Value - 1, 2) & ")"
   'dbgLASImport.Columns(ColIndex).Value = lValue
End Sub


Private Sub dbgLASImportPreview_BeforeDelete(Cancel As Integer)
   If MsgBox("Do you really want to delete the selected row?", vbQuestion Or vbYesNo) = vbNo Then
      Cancel = True
   End If
End Sub

Private Sub dbgLASImportPreview_Error(ByVal DataError As Integer, Response As Integer)
   'MsgBox "Error" & DataError
   Response = 0
End Sub

Private Sub dbgLASImportPreview_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
If dbgLASImportPreview.row = -1 Then
   Exit Sub
End If

If dbgLASImportPreview.SelBookmarks.Count > 0 Then
   dbgLASImportPreview.SelBookmarks.Remove 0
End If
dbgLASImportPreview.SelBookmarks.Add dbgLASImportPreview.RowBookmark(dbgLASImportPreview.row)

End Sub

Private Sub Form_Load()

   FontFormControls Me
   
   OKButton.Enabled = False
   cmdGenerate.Enabled = False

   frmLASImport.dbgLASImportPreview.MarqueeStyle = dbgHighlightRow

   sColNames = Split(sColumnNames, "~")
   sColDesc = Split(sColumnNameDescriptions, "~")
   
   Init_LASImportSelection
   Init_LASImportPreview
   
   dbgLASImport.Splits(0).Columns(2).Visible = False
   dbgLASImport.Splits(0).Columns(3).Visible = False
   dbgLASImport.Splits(0).Columns(4).Visible = False

   On Error GoTo 0
   Set cu = New PDSIUOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load cu.ConnectionString, Cur_DisplayUnit
   
   MakeReadOnly True, True
   
End Sub

Private Sub Init_LASImportPreview()
Dim lRow As Long

   Do While dbgLASImportPreview.Columns.Count > 4
      dbgLASImportPreview.Columns.Remove 4
   Loop
   
   Set xLASImportPreview = New XArrayDB
   xLASImportPreview.ReDim 0, 0, 0, 3
   Do While xLASImportPreview.Count(1) > 0
      lRow = xLASImportPreview.DeleteRows(0)
   Loop
   dbgLASImportPreview.Array = xLASImportPreview
   dbgLASImportPreview.Rebind
End Sub


Private Sub Init_LASImportSelection()
Dim iVar As Integer
Dim oColumn As TrueDBGrid80.Column

   iArrCnt = UBound(sColNames)
   Set xLASImport = New XArrayDB
   xLASImport.ReDim 0, iArrCnt - 1, 0, 4

   On Error Resume Next
   For iVar = 0 To iArrCnt - 1
      xLASImport.Value(iVar, 0) = sColNames(iVar + 1)
      xLASImport.Value(iVar, 1) = sColDesc(iVar + 1)
   Next iVar
   
   dbgLASImport.AnchorRightColumn = False
   dbgLASImport.Splits(0).AnchorRightColumn = False
   
   dbgLASImport.Array = xLASImport
   dbgLASImport.Rebind
End Sub


Private Sub OKButton_Click()
   ImportToRWEB
End Sub


Private Sub ImportToRWEB()
Dim sSQL As String
Dim lErr As Long
Dim sErr As String
Dim bInTrans As Boolean
Dim bDoneOne As Boolean
Dim lVar As Long
Dim sFieldToUpdate As String
Dim sngDataValue As String
Dim lRow As Long
Dim nRows As Long


   On Error GoTo err_handler
   bInTrans = False
   
   RWEB_Open
   cnRweb.BeginTrans
   bInTrans = True
   
   bDoneOne = False
   nRows = xLASImportPreview.Count(1)
   For lRow = 0 To nRows - 1
      sSQL = "UPDATE SWC_Shot_Table SET "
      For lVar = 4 To (dbgLASImportPreview.Columns.Count - 2)  'Minus extra 1 for UpdateDepth column
         If lVar > 4 Then
            sSQL = sSQL & ","
         End If
         sFieldToUpdate = dbgLASImportPreview.Columns(lVar).DataField
         'sngDataValue = dbgLASImportPreview.Columns(lVar).CellValue(dbgLASImportPreview.RowBookmark(lRow))
         sngDataValue = dbgLASImportPreview.Columns(lVar).CellValue(lRow)
         sSQL = sSQL & sFieldToUpdate & "=" & cu.storeY("SWC_Shot_Table", sFieldToUpdate, sngDataValue)
      Next lVar
      'If CStr(dbgLASImportPreview.Columns(dbgLASImportPreview.Columns.Count - 1).CellValue(lRow)) <> "0" Then
      '   sSQL = sSQL & ", SWC_Depth=" & CU.storeY("SWC_Shot_Table", "SWC_Depth", dbgLASImportPreview.Columns(3).CellValue(lRow))
      'End If
      'sSQL = sSQL & " WHERE SWCAuto=" & SqlChar(dbgLASImportPreview.Columns(0).CellValue(dbgLASImportPreview.RowBookmark(lRow)))
      sSQL = sSQL & " WHERE SWCAuto=" & SqlChar(dbgLASImportPreview.Columns(0).CellValue(lRow))
   
      cnRweb.Execute sSQL
   Next lRow
   
   cnRweb.CommitTrans
   
exit_sub:
   
   RWEB_Close
   
   Unload Me
   
   Exit Sub
   
err_handler:
   lErr = Err.Number
   sErr = Err.Description
   
   If bInTrans Then
      cnRweb.RollbackTrans
   End If
   RWEB_Close
   
   LogError lErr, sErr, Me.Name & ".ImportToRWEB"
   
   Exit Sub
End Sub



Private Sub SaveTempCurveData()
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream

Dim bInAsciiLog As Boolean
Dim bInVersion As Boolean
Dim bInCommand As Boolean
Dim bInComment As Boolean
Dim bInParameter As Boolean
Dim bInCurve As Boolean

Dim sTxt As String
Dim sDelim As String

Dim sDepth As Single
Dim sGammaRay As Single

Dim iOfs As Integer
Dim iStart As Integer

Dim iPlotValue As Integer
Dim iLoop As Long
Dim bNoPlotData As Boolean
Dim dConvFactor As Double
Dim sPlotItemName As String

Dim sSQL As String
Dim rs As ADODB.Recordset
Dim sngDepth As Single
Dim bFoundRec As Boolean

Dim iRow As Long
Dim sFieldToUpdate As String
Dim sDataTxt As String
Dim iCurveValue As Integer
Dim sngFieldData As Single
   
Dim nPreviewRow As Long
Dim nPreviewCol As Long
   
Dim nLines As Long

Dim sngMinDepth As Single
Dim sngMaxDepth As Single
Dim oRSLAS As ADODB.Recordset

   LASDelim = UCase(LASDelim)
   sDelim = " "
   
   If UCase(LASDelim) = "COMMA" Then
      sDelim = ","
   ElseIf UCase(LASDelim) = "TAB" Then
      sDelim = vbTab
   ElseIf UCase(LASDelim) = "SPACE" Then
      sDelim = " "
   End If
   
   Set cu = New PDSIUOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load cu.ConnectionString, Cur_DisplayUnit

   iPlotValue = 2
   
   '4
   
Screen.MousePointer = vbHourglass
DoEvents

   sSQL = "SELECT MIN(SWC_Depth) AS MinSWC_Depth, MAX(SWC_Depth) AS MaxSWC_Depth "
   sSQL = sSQL & " FROM SWC_Shot_Table "
   sSQL = sSQL & " WHERE WRAuto = " & SqlChar(frmSWCMain.lCurrentLoggingRun)
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.CursorLocation = adUseClient
   rs.Open sSQL, cnRweb, adOpenDynamic, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("MinSWC_Depth").Value) Then
            sngMinDepth = cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("MinSWC_Depth").Value) - 100
         End If
         If Not IsNull(rs.Fields("MaxSWC_Depth").Value) Then
            sngMaxDepth = cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("MaxSWC_Depth").Value) + 100
         End If
      End If
   End If
   
   
''   sSQL = "SELECT SWCAuto,Shot_Number,SWC_Number,CONVERT(NUMERIC(12,3),SWC_Depth) SWC_Depth "
''   For iRow = 0 To xLASImport.UpperBound(1)
''      If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
''         sFieldToUpdate = dbgLASImport.Columns(0).CellValue(dbgLASImport.RowBookmark(iRow)) 'xLASImport.Value(iRow, 0)
''         sSQL = sSQL & "," & sFieldToUpdate
''      End If
''   Next iRow
''   sSQL = sSQL & " FROM SWC_Shot_Table "
''   sSQL = sSQL & " WHERE WRAuto = " & SqlChar(frmSWCMain.lCurrentLoggingRun)
''   Set rs = New ADODB.Recordset
''   RWEB_Open
''   rs.CursorLocation = adUseClient
''   rs.Open sSQL, cnRweb, adOpenDynamic, adLockReadOnly, adCmdText
''   Set rs.ActiveConnection = Nothing
''   RWEB_Close
   
   '1m = 3.28083989501312 ft

'    dConvFactor = 1
'
'   'Metre -> Feet
'   If UCase(Left$(cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "F" Then
'      If UCase(Left$(sDepthUnit, 1)) = "M" Then
'         dConvFactor = CDbl(3.28083989501312)
'      End If
'   End If
'
'   'Feet -> Metre
'   If UCase(Left$(cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "M" Then
'      If UCase(Left$(sDepthUnit, 1)) = "F" Then
'         dConvFactor = 1 / CDbl(3.28083989501312)
'      End If
'   End If
   
   Set oRSLAS = New ADODB.Recordset
   oRSLAS.CursorLocation = adUseClient
   oRSLAS.Open sTempLASFile
   
   Set oFS = New Scripting.FileSystemObject
   Set oTS = oFS.OpenTextFile(sLASFile, ForReading)
   
   'If Not oTS.AtEndOfStream Then
   '   sTxt = oTS.ReadLine
   'End If
   
   Do While Not oTS.AtEndOfStream
      nLines = oTS.Line
      lblProcessLine.Caption = Format$(nLines)
      lblProcessLine.Refresh
      
      sTxt = oTS.ReadLine
      
      DoEvents
      
      bInComment = (Left$(sTxt, 1) = "#")
      bInCommand = (Left$(sTxt, 1) = "~")
      
      If bInCommand Then

         If Left$(sTxt, 2) = "~A" Then
            bInAsciiLog = True
            bInVersion = False
            bInParameter = False
            bInCurve = False
         ElseIf Left$(sTxt, 2) = "~V" Then
            bInVersion = True
            bInAsciiLog = False
            bInParameter = False
            bInCurve = False
         ElseIf Left$(sTxt, 2) = "~P" Then
            bInParameter = True
            bInVersion = False
            bInAsciiLog = False
            bInCurve = False
         ElseIf Left$(sTxt, 2) = "~C" Then
            bInCurve = True
            bInVersion = False
            bInAsciiLog = False
            bInParameter = False
         Else
            bInCurve = False
            bInVersion = False
            bInAsciiLog = False
            bInParameter = False
         End If
      End If
   
      If Not bInCommand Then
         If bInComment Then
'            Debug.Print sTxt
         End If
         
         If bInVersion Then
'            Debug.Print sTxt
         End If
         
         If bInParameter Then
'            Debug.Print sTxt
         End If
         
         If bInCurve Then
'            Debug.Print sTxt
         End If
         
         If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
            'Stop
            'find first field - DEPTH
            iStart = 1
            iOfs = InStr(iStart, sTxt, sDelim)
            Do While iOfs = iStart
               iStart = iStart + 1
               iOfs = InStr(iStart, sTxt, sDelim)
            Loop
            
            sDepth = Val(Left$(sTxt, iOfs - 1))
            
            If sDepth >= sngMinDepth And sDepth <= sngMaxDepth Then
               oRSLAS.AddNew
               oRSLAS.Fields("Depth").Value = Format(sDepth, "0.000")
                  
               sTxt = Mid$(sTxt, iOfs + 1)
               
               For iRow = 0 To xLASImport.UpperBound(1)
                  If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
                     sFieldToUpdate = dbgLASImport.Columns(0).CellValue(dbgLASImport.RowBookmark(iRow)) 'xLASImport.Value(iRow, 0)
                     iCurveValue = dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow))  'xLASImport.Value(iRow, 2)
                     
                     sDataTxt = sTxt
                              
                     bNoPlotData = False
                  
                     'Skip to plot data
                     For iLoop = 2 To (iCurveValue - 1)
                        iStart = 1
                        iOfs = InStr(iStart, sDataTxt, sDelim)
                        Do While iOfs = iStart And iOfs <> 0
                           iStart = iStart + 1
                           iOfs = InStr(iStart, sDataTxt, sDelim)
                        Loop
                        If iOfs <> 0 Then
                           sDataTxt = Mid$(sDataTxt, iOfs + 1)
                        Else
                           bNoPlotData = True
                           Exit For
                        End If
                     Next
                  
                     'Should now be at plot data
                     If Not bNoPlotData Or (iLoop = iCurveValue) Then
                        iStart = 1
                        iOfs = InStr(iStart, sDataTxt, sDelim)
                        Do While iOfs = iStart And iOfs <> 0
                           iStart = iStart + 1
                           iOfs = InStr(iStart, sDataTxt, sDelim)
                        Loop
                        If iOfs <> 0 Then
                           sngFieldData = Val(Left$(sDataTxt, iOfs - 1))
                           sDataTxt = Mid$(sDataTxt, iOfs + 1)
                        Else
                           sngFieldData = Val(sDataTxt)
                        End If
                           
                        'oSeries.SeriesPoints.Add sGammaRay, sDepth
                        'rs.Fields(sFieldToUpdate).Value = cu.storeY("SWC_Shot_Table", sFieldToUpdate, sngFieldData)
                        
                        'Put in preview grid
                        'For nPreviewCol = 0 To dbgLASImportPreview.Columns.Count
                        '   If dbgLASImportPreview.Columns(nPreviewCol).DataField = sFieldToUpdate Then
                              oRSLAS.Fields(sFieldToUpdate).Value = Format(sngFieldData, "0.000")
                        '      xLASImportPreview.Value(nPreviewRow, nPreviewCol) = sngFieldData
                        '      Exit For
                        '   End If
                        'Next nPreviewCol
                     End If
                  End If
               Next iRow
               
               
               oRSLAS.Update
               
               'Kill sTempLASFile
               'oRSLAS.Save
            
            End If   'If sDepth >= sngMinDepth And sDepth <= sngMaxDepth Then
         End If   'If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
      End If
   
   Loop
   
   On Error Resume Next
   Kill sTempLASFile
   
   oRSLAS.Save
   
   If Not (oRSLAS Is Nothing) Then
      If oRSLAS.State <> adStateClosed Then
         oRSLAS.Close
      End If
   End If
   ReleaseObject oRSLAS
   
End Sub


Private Sub LoadCurveDataXX()
'Dim oFS As Scripting.FileSystemObject
'Dim oTS As Scripting.TextStream
'
'Dim bInAsciiLog As Boolean
'Dim bInVersion As Boolean
'Dim bInCommand As Boolean
'Dim bInComment As Boolean
'Dim bInParameter As Boolean
'Dim bInCurve As Boolean
'
'Dim sTxt As String
'Dim sDelim As String
'
'Dim sDepth As Single
'Dim sGammaRay As Single
'
'Dim iOfs As Integer
'Dim iStart As Integer
'
'Dim iPlotValue As Integer
'Dim iLoop As Long
'Dim bNoPlotData As Boolean
'Dim dConvFactor As Double
'Dim sPlotItemName As String
'
'Dim sSQL As String
'Dim rs As ADODB.Recordset
'Dim sngDepth As Single
'Dim bFoundRec As Boolean
'
'Dim iRow As Long
'Dim sFieldToUpdate As String
'Dim sDataTxt As String
'Dim iCurveValue As Integer
'Dim sngFieldData As Single
'
'Dim nPreviewRow As Long
'Dim nPreviewCol As Long
'
'Dim nLines As Long
'
'Dim sngMinDepth As Single
'Dim sngMaxDepth As Single
'
'   LASDelim = UCase(LASDelim)
'   sDelim = " "
'
'   If UCase(LASDelim) = "COMMA" Then
'      sDelim = ","
'   ElseIf UCase(LASDelim) = "TAB" Then
'      sDelim = vbTab
'   ElseIf UCase(LASDelim) = "SPACE" Then
'      sDelim = " "
'   End If
'
'   Set CU = New Geol_UOM.UOM
'   CU.ConnectionString = cnRweb.ConnectionString
'   CU.Load
'
'   iPlotValue = 2
'
'   '4
'
'Screen.MousePointer = vbHourglass
'DoEvents
'
'   sSQL = "SELECT MIN(SWC_Depth) AS MinSWC_Depth, MAX(SWC_Depth) AS MaxSWC_Depth "
'   sSQL = sSQL & " FROM SWC_Shot_Table "
'   sSQL = sSQL & " WHERE WRAuto = " & SqlChar(frmSWCMain.lCurrentLoggingRun)
'   Set rs = New ADODB.Recordset
'   RWEB_Open
'   rs.CursorLocation = adUseClient
'   rs.Open sSQL, cnRweb, adOpenDynamic, adLockReadOnly, adCmdText
'   Set rs.ActiveConnection = Nothing
'   RWEB_Close
'   If rs.State = adStateOpen Then
'      If Not rs.EOF Then
'         If Not IsNull(rs.Fields("MinSWC_Depth").Value) Then
'            sngMinDepth = CU.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("MinSWC_Depth").Value)
'         End If
'         If Not IsNull(rs.Fields("MaxSWC_Depth").Value) Then
'            sngMaxDepth = CU.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("MaxSWC_Depth").Value)
'         End If
'      End If
'   End If
'
'
'   sSQL = "SELECT SWCAuto,Shot_Number,SWC_Number,CONVERT(NUMERIC(12,3),SWC_Depth) SWC_Depth "
'   For iRow = 0 To xLASImport.UpperBound(1)
'      If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
'         sFieldToUpdate = dbgLASImport.Columns(0).CellValue(dbgLASImport.RowBookmark(iRow)) 'xLASImport.Value(iRow, 0)
'         sSQL = sSQL & "," & sFieldToUpdate
'      End If
'   Next iRow
'   sSQL = sSQL & " FROM SWC_Shot_Table "
'   sSQL = sSQL & " WHERE WRAuto = " & SqlChar(frmSWCMain.lCurrentLoggingRun)
'   Set rs = New ADODB.Recordset
'   RWEB_Open
'   rs.CursorLocation = adUseClient
'   rs.Open sSQL, cnRweb, adOpenDynamic, adLockReadOnly, adCmdText
'   Set rs.ActiveConnection = Nothing
'   RWEB_Close
'
'   '1m = 3.28083989501312 ft
'
''    dConvFactor = 1
''
''   'Metre -> Feet
''   If UCase(Left$(cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "F" Then
''      If UCase(Left$(sDepthUnit, 1)) = "M" Then
''         dConvFactor = CDbl(3.28083989501312)
''      End If
''   End If
''
''   'Feet -> Metre
''   If UCase(Left$(cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "M" Then
''      If UCase(Left$(sDepthUnit, 1)) = "F" Then
''         dConvFactor = 1 / CDbl(3.28083989501312)
''      End If
''   End If
'
'
'   Set oFS = New Scripting.FileSystemObject
'   Set oTS = oFS.OpenTextFile(sLASFile, ForReading)
'
'   'If Not oTS.AtEndOfStream Then
'   '   sTxt = oTS.ReadLine
'   'End If
'
'   Do While Not oTS.AtEndOfStream
'      nLines = oTS.Line
'      lblProcessLine.Caption = Format$(nLines)
'      lblProcessLine.Refresh
'
'      sTxt = oTS.ReadLine
'
'      DoEvents
'
'      bInComment = (Left$(sTxt, 1) = "#")
'      bInCommand = (Left$(sTxt, 1) = "~")
'
'      If bInCommand Then
'
'         If Left$(sTxt, 2) = "~A" Then
'            bInAsciiLog = True
'            bInVersion = False
'            bInParameter = False
'            bInCurve = False
'         ElseIf Left$(sTxt, 2) = "~V" Then
'            bInVersion = True
'            bInAsciiLog = False
'            bInParameter = False
'            bInCurve = False
'         ElseIf Left$(sTxt, 2) = "~P" Then
'            bInParameter = True
'            bInVersion = False
'            bInAsciiLog = False
'            bInCurve = False
'         ElseIf Left$(sTxt, 2) = "~C" Then
'            bInCurve = True
'            bInVersion = False
'            bInAsciiLog = False
'            bInParameter = False
'         Else
'            bInCurve = False
'            bInVersion = False
'            bInAsciiLog = False
'            bInParameter = False
'         End If
'      End If
'
'      If Not bInCommand Then
'         If bInComment Then
''            Debug.Print sTxt
'         End If
'
'         If bInVersion Then
''            Debug.Print sTxt
'         End If
'
'         If bInParameter Then
''            Debug.Print sTxt
'         End If
'
'         If bInCurve Then
''            Debug.Print sTxt
'         End If
'
'         If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
'            'Stop
'            'find first field - DEPTH
'            iStart = 1
'            iOfs = InStr(iStart, sTxt, sDelim)
'            Do While iOfs = iStart
'               iStart = iStart + 1
'               iOfs = InStr(iStart, sTxt, sDelim)
'            Loop
'
'            sDepth = Val(Left$(sTxt, iOfs - 1))
'
'            If sDepth >= sngMinDepth And sDepth <= sngMaxDepth Then
'
'               sTxt = Mid$(sTxt, iOfs + 1)
'
'               'sDepth = (sDepth * dConvFactor) - dRTElevation
'
'               bFoundRec = False
'               sDepth = CU.storeY("SWC_Shot_Table", "SWC_Depth", sDepth)
'               sDepth = Format(sDepth, "0.000")
'               If rs.State = adStateOpen Then
'
'                  rs.MoveFirst
'                  rs.Find "SWC_Depth=" & sDepth
'
'                  If Not (rs.BOF Or rs.EOF) Then
'                  'Do While Not rs.EOF
'                  '   If Not IsNull(rs.Fields("SWC_Depth").Value) Then
'                  '      'sngDepth = cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("SWC_Depth").Value)
'                  '      sngDepth = rs.Fields("SWC_Depth").Value
'                  '   Else
'                  '      sngDepth = 0
'                  '   End If
'                  '   If sngDepth = sDepth Then
'                        bFoundRec = True
'                  '
'                        xLASImportPreview.ReDim 0, xLASImportPreview.UpperBound(1) + 1, 0, xLASImportPreview.UpperBound(2) '6 '3 + iArrCnt
'                        nPreviewRow = xLASImportPreview.UpperBound(1)
'                  '      Exit Do
'                  '   End If
'                  '   rs.MoveNext
'                  'Loop
'                  End If
'               End If
'
'               If bFoundRec Then
'
'                  xLASImportPreview.Value(nPreviewRow, 0) = rs.Fields("SWCAuto").Value
'                  xLASImportPreview.Value(nPreviewRow, 1) = rs.Fields("Shot_Number").Value
'                  xLASImportPreview.Value(nPreviewRow, 2) = rs.Fields("SWC_Number").Value
'                  xLASImportPreview.Value(nPreviewRow, 3) = Format(CU.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("SWC_Depth").Value), "0.0")
'
'                  For iRow = 0 To xLASImport.UpperBound(1)
'                     If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
'                        sFieldToUpdate = dbgLASImport.Columns(0).CellValue(dbgLASImport.RowBookmark(iRow)) 'xLASImport.Value(iRow, 0)
'                        iCurveValue = dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow))  'xLASImport.Value(iRow, 2)
'
'                        sDataTxt = sTxt
'
'                        bNoPlotData = False
'
'                        'Skip to plot data
'                        For iLoop = 2 To (iCurveValue - 1)
'                           iStart = 1
'                           iOfs = InStr(iStart, sDataTxt, sDelim)
'                           Do While iOfs = iStart And iOfs <> 0
'                              iStart = iStart + 1
'                              iOfs = InStr(iStart, sDataTxt, sDelim)
'                           Loop
'                           If iOfs <> 0 Then
'                              sDataTxt = Mid$(sDataTxt, iOfs + 1)
'                           Else
'                              bNoPlotData = True
'                              Exit For
'                           End If
'                        Next
'
'                        'Should now be at plot data
'                        If Not bNoPlotData Or (iLoop = iCurveValue) Then
'                           iStart = 1
'                           iOfs = InStr(iStart, sDataTxt, sDelim)
'                           Do While iOfs = iStart And iOfs <> 0
'                              iStart = iStart + 1
'                              iOfs = InStr(iStart, sDataTxt, sDelim)
'                           Loop
'                           If iOfs <> 0 Then
'                              sngFieldData = Val(Left$(sDataTxt, iOfs - 1))
'                              sDataTxt = Mid$(sDataTxt, iOfs + 1)
'                           Else
'                              sngFieldData = Val(sDataTxt)
'                           End If
'
'                           'oSeries.SeriesPoints.Add sGammaRay, sDepth
'                           'rs.Fields(sFieldToUpdate).Value = cu.storeY("SWC_Shot_Table", sFieldToUpdate, sngFieldData)
'
'                           'Put in preview grid
'                           For nPreviewCol = 0 To dbgLASImportPreview.Columns.Count
'                              If dbgLASImportPreview.Columns(nPreviewCol).DataField = sFieldToUpdate Then
'                                 xLASImportPreview.Value(nPreviewRow, nPreviewCol) = sngFieldData
'                                 Exit For
'                              End If
'                           Next nPreviewCol
'                        End If
'                     End If
'                  Next iRow
'
'                  dbgLASImportPreview.Rebind
'                  dbgLASImportPreview.Refresh
'
'                  'rs.Update
'
'
'               End If
'
'               oRSLAS.Update
'
'            End If   'DepthCheck
'
'         End If   'If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
'      End If
'
'   Loop
'
'   dbgLASImportPreview.Enabled = True
'
'   Screen.MousePointer = vbDefault
'   DoEvents
'   RWEB_Close
   
End Sub

