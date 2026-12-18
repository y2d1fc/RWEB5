VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Begin VB.Form frmPasteData 
   Caption         =   "Xxxxxxxx Xxxx From Clipboard"
   ClientHeight    =   6480
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14340
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   86
   Icon            =   "frmPasteData.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   OLEDropMode     =   1  'Manual
   ScaleHeight     =   6480
   ScaleWidth      =   14340
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraMappableData 
      Caption         =   "Mappable Data"
      Height          =   2715
      Left            =   360
      TabIndex        =   6
      Top             =   2100
      Width           =   3045
      Begin MSComctlLib.ListView ListView1 
         Height          =   2235
         Left            =   90
         TabIndex        =   7
         Top             =   210
         Width           =   2745
         _ExtentX        =   4842
         _ExtentY        =   3942
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         FullRowSelect   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         NumItems        =   0
      End
   End
   Begin VB.CommandButton cmdPaste 
      Caption         =   "Paste from Clipboard"
      Height          =   525
      Left            =   3810
      Picture         =   "frmPasteData.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   5880
      UseMaskColor    =   -1  'True
      Width           =   2115
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Enabled         =   0   'False
      Height          =   525
      Left            =   6330
      TabIndex        =   3
      Top             =   5880
      Width           =   1365
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   525
      Left            =   7800
      TabIndex        =   2
      Top             =   5880
      Width           =   1365
   End
   Begin VB.Frame Frame1 
      Caption         =   "Xxxxxxxx Xxxx (Pasted)"
      Height          =   2895
      Left            =   3870
      TabIndex        =   0
      Top             =   2130
      Width           =   7065
      Begin TrueDBGrid60.TDBGrid tdbgPasteData 
         Height          =   1635
         Left            =   150
         OleObjectBlob   =   "frmPasteData.frx":09CC
         TabIndex        =   1
         Top             =   930
         Width           =   6795
      End
      Begin TrueDBGrid60.TDBGrid TDBGrid1 
         Height          =   480
         Left            =   150
         OleObjectBlob   =   "frmPasteData.frx":467B
         TabIndex        =   9
         Top             =   240
         Width           =   6765
      End
   End
   Begin MSComctlLib.ImageList ImageList_14h 
      Left            =   1560
      Top             =   5760
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   14
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPasteData.frx":8325
            Key             =   "imgAttribute"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPasteData.frx":8427
            Key             =   "imgAttributeTicked"
         EndProperty
      EndProperty
   End
   Begin VB.Label lblCue 
      BackColor       =   &H80000018&
      Caption         =   "Click Mappable Data item (above), then drag to appropriate Xxxxxxxx Xxxx column (right) to map."
      ForeColor       =   &H80000017&
      Height          =   705
      Left            =   450
      TabIndex        =   5
      Top             =   5100
      Width           =   2835
   End
   Begin VB.Shape shpCue 
      BorderColor     =   &H80000010&
      FillColor       =   &H80000018&
      FillStyle       =   0  'Solid
      Height          =   870
      Left            =   360
      Shape           =   4  'Rounded Rectangle
      Top             =   4980
      Width           =   3030
   End
   Begin VB.Label lblFirstStep 
      BackColor       =   &H80000018&
      Caption         =   "Copy your Xxxxxxxx Xxxx to the Clipboard and click on the Paste from Clipboard button to continue."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000017&
      Height          =   855
      Left            =   180
      TabIndex        =   8
      Top             =   180
      Width           =   4905
   End
   Begin VB.Shape shpFirstStep 
      BorderColor     =   &H80000010&
      FillColor       =   &H80000018&
      FillStyle       =   0  'Solid
      Height          =   1080
      Left            =   60
      Shape           =   4  'Rounded Rectangle
      Top             =   60
      Width           =   5160
   End
   Begin VB.Shape shpFirstStepShadow 
      BorderColor     =   &H80000015&
      FillColor       =   &H80000015&
      FillStyle       =   0  'Solid
      Height          =   1080
      Left            =   75
      Shape           =   4  'Rounded Rectangle
      Top             =   75
      Width           =   5160
   End
End
Attribute VB_Name = "frmPasteData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public StdFuncs As PDSIPaste.StdFunctions

Private Const FORM_MIN_WIDTH = 9420 '10995
Private Const FORM_MIN_HEIGHT = 8205
Private rsData As ADODB.Recordset
Private xGasData As XArrayDBObject.XArrayDB
Private dblGapX As Double
Private dblGapY As Double
'Private cu As PDSIUOM.uom
'Public szLoggingRunID As String
'Private colColumnDefs As Collection

'Private cuSI As PDSIUOM.uomsi

Private sMouseX As Single
Private sMouseY As Single
Private xHdr As XArrayDBObject.XArrayDB
Private sDragDropData As String

Private sCueText As String

Private mStartWidth As Single
Private mStartHeight As Single


Public Sub InitFormSize(initWidth As Single, initHeight As Single)
   mStartWidth = initWidth
   mStartHeight = initHeight
End Sub

Private Sub cmdClose_Click()
   Unload Me
End Sub


Private Sub ResetCueText()
   If lblCue.Caption <> sCueText Then
      lblCue.Caption = sCueText
   End If
End Sub

Private Sub SetCueText(ByVal sText As String)
   If sText <> "" Then
      lblCue.Caption = sText
   Else
      ResetCueText
   End If
End Sub

Private Sub cmdClose_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   ResetCueText
End Sub

Private Sub preprocesSurveyData()
'this method recalculate Lat_Deg and Long_Deg value
'based on its Lat_Hemi and Long_Hemi


Dim tmpColDef As CFieldDef
Dim intLatDegColumnIndex As Integer
Dim intLongDegColumnIndex As Integer
Dim intLatHemiColumnIndex As Integer
Dim intLongHemiColumnIndex As Integer
Dim intIndex As Integer

   If Not ((UCase(StdFuncs.DataTable) = "DIR_SURVEY_STATION") And StdFuncs.ImportGeoPosition) Then
      Exit Sub
   End If
   
   For Each tmpColDef In StdFuncs.FieldDefs ' colColumnDefs
      If (UCase(tmpColDef.DataName) = "LAT_DEG") Then
         intLatDegColumnIndex = tmpColDef.MapColumnNo
      End If
      If (UCase(tmpColDef.DataName) = "LONG_DEG") Then
         intLongDegColumnIndex = tmpColDef.MapColumnNo
      End If
      If (UCase(tmpColDef.DataName) = "#LAT_HEMI") Then
         intLatHemiColumnIndex = tmpColDef.MapColumnNo
         tmpColDef.MapColumnNo = -1    'will be ignored when generating SQL statement
      End If
      If (UCase(tmpColDef.DataName) = "#LONG_HEMI") Then
         intLongHemiColumnIndex = tmpColDef.MapColumnNo
         tmpColDef.MapColumnNo = -1    'will be ignored when generating SQL statement
      End If
   Next

'calculate Lat and Long degree with its Hemisphere
Dim lRow As Long
Dim sHemi As String
Dim intValue As Integer

   'xGasData(lRow, tmpColDef.MapColumnNo) 'started from row 2
   For lRow = 2 To xGasData.UpperBound(1)
      'Lat
      If intLatHemiColumnIndex <> -1 Then
         sHemi = UCase(xGasData(lRow, intLatHemiColumnIndex))
         If sHemi = "S" Then
            intValue = CInt(xGasData(lRow, intLatDegColumnIndex))
            xGasData(lRow, intLatDegColumnIndex) = -1 * intValue
         End If
      End If
      
      'Long
      If intLongHemiColumnIndex <> -1 Then
         sHemi = UCase(xGasData(lRow, intLongHemiColumnIndex))
         If sHemi = "W" Then
            intValue = CInt(xGasData(lRow, intLongDegColumnIndex))
            xGasData(lRow, intLongDegColumnIndex) = -1 * intValue
         End If
      End If
   Next

End Sub

Private Sub cmdOK_Click()
Dim sSQL As String
Dim sSQLColumns As String
Dim sSQLValues As String
Dim sTable As String

Dim lRow As Long
Dim lCol As Long
Dim sDataField As String
Dim tmpColDef As CFieldDef
Dim sBuf As String

   Screen.MousePointer = vbHourglass

   'Check mandatory fields
   For Each tmpColDef In StdFuncs.FieldDefs ' colColumnDefs
      If tmpColDef.MapColumnNo = -1 And tmpColDef.IsMandatory Then      'Not selected and Mandatory
         sBuf = sBuf & tmpColDef.FriendlyName & vbCr
      End If
   Next
   
   If sBuf <> "" Then
      sBuf = "The following Mandatory fields have not been mapped." & vbCr & vbCr & sBuf
      sBuf = sBuf & vbCr & "The Paste operation can not proceed until these fields are mapped."
      MsgBox sBuf, vbExclamation + vbOKOnly, StdFuncs.PasteCaption
      GoTo exit_sub
   End If
   
   sTable = StdFuncs.DataTable '"Wireline_Pressure_Data_Table"
   
   
   'AS-20140430
   Call preprocesSurveyData
   
'   sSQLColumns = " (WPDAuto,WRAuto"
'   For lCol = 0 To xGasData.UpperBound(2)
'      sDataField = tdbgPasteData.Columns(lCol).Name
'      If sDataField <> "" Then
'         sSQLColumns = sSQLColumns & "," & sDataField
'      End If
'   Next
'   sSQLColumns = sSQLColumns & ") "
   
   'sSQLColumns = " (WPDAuto,WRAuto"
   
   sSQLColumns = " (" & StdFuncs.PKeyName & "," & StdFuncs.FKeyName
   
   For Each tmpColDef In StdFuncs.FieldDefs ' colColumnDefs
      If tmpColDef.MapColumnNo <> -1 Then
         sSQLColumns = sSQLColumns & "," & tmpColDef.DataName
      End If
   Next
   sSQLColumns = sSQLColumns & ") "

   
   For lRow = 0 To xGasData.UpperBound(1)
      
      'Primary Key
      sSQLValues = " (" & SqlChar(CreateGUID)
      'Foreign Key - Header table
      'sSQLValues = sSQLValues & "," & SqlChar(szLoggingRunID)
      sSQLValues = sSQLValues & "," & SqlChar(StdFuncs.FKeyID)
      
      For Each tmpColDef In StdFuncs.FieldDefs 'colColumnDefs
      'For lCol = 0 To xGasData.UpperBound(2)
         'sDataField = tdbgPasteData.Columns(lCol).Name
         'If sDataField <> "" Then    'Using column??
         
         If tmpColDef.MapColumnNo <> -1 Then 'Using column??
            sDataField = tmpColDef.DataName
            On Error Resume Next
            If xGasData(lRow, tmpColDef.MapColumnNo) <> "" Then  'Empty value
               
               sBuf = xGasData(lRow, tmpColDef.MapColumnNo)
               
               If tmpColDef.HasUOM Then
                  If IsNumeric(sBuf) Then
                     If tmpColDef.AltUnitName = tmpColDef.UnitName Then
                        If sDataField = "Pretest_Depth_TVDSS" Then
                           sSQLValues = sSQLValues & "," & Abs(g_CU.storeY(sTable, sDataField, sBuf))
                        Else
                           sSQLValues = sSQLValues & "," & g_CU.storeY(sTable, sDataField, sBuf)
                        End If
                     Else
                        If sDataField = "Pretest_Depth_TVDSS" Then
                           sSQLValues = sSQLValues & "," & Abs(g_CUsi.calcsi(sTable, sDataField, sBuf, tmpColDef.AltUnitName))
                        Else
                           sSQLValues = sSQLValues & "," & g_CUsi.calcsi(sTable, sDataField, sBuf, tmpColDef.AltUnitName)
                        End If
                     End If
                  Else
                     If tmpColDef.IsMandatory Then
                        sSQLValues = sSQLValues & ",0"
                     Else
                        sSQLValues = sSQLValues & ",NULL"
                     End If
                  End If
                  
               ElseIf tmpColDef.IsText Then
                  If tmpColDef.MaxTextLen > 0 Then
                     sSQLValues = sSQLValues & "," & SqlChar(Left$(sBuf, tmpColDef.MaxTextLen))
                  Else
                     sSQLValues = sSQLValues & "," & SqlChar(sBuf)
                  End If
                  
               ElseIf tmpColDef.IsDate Then
                  If IsValidDate(sBuf) Then
                     sSQLValues = sSQLValues & "," & SqlChar(Format$(sBuf, "dd-Mmm-yyyy Hh:nn:ss"))
                  Else
                     sSQLValues = sSQLValues & ",NULL"
                  End If
               
               ElseIf tmpColDef.IsBoolean Then
                  sBuf = UCase(sBuf)
                  If sBuf = "1" Or sBuf = "-1" Or sBuf = "TRUE" Or sBuf = "YES" Or sBuf = "ON" Then
                     sSQLValues = sSQLValues & ",1"
                  Else
                     sSQLValues = sSQLValues & ",0"
                  End If
               
               Else
                  If IsNumeric(sBuf) Then
                     sSQLValues = sSQLValues & "," & sBuf
                  Else
                     If tmpColDef.IsMandatory Then
                        sSQLValues = sSQLValues & ",0"
                     Else
                        sSQLValues = sSQLValues & ",NULL"
                     End If
                  End If
               End If
            Else
               If tmpColDef.IsBoolean Then
                  sSQLValues = sSQLValues & ",0"
               Else
                  sSQLValues = sSQLValues & ",NULL"
               End If
            End If
            
            If Err.Number <> 0 Then
'               If (Err.Number = -2147220814) Or (Err.Number = -2147220824) Then
'                  sSQLValues = sSQLValues & "," & sBuf
'               Else
               If tmpColDef.IsBoolean Then
                  sSQLValues = sSQLValues & ",0"
               Else
                  sSQLValues = sSQLValues & ",NULL"
               End If
'               End If
            End If
         End If
      Next
      
'      On Error Resume Next
'      If xGasData(lRow, 0) <> "" Then
'         sSQLValues = sSQLValues & "," & cu.storeY(sTable, "Pretest_Depth_TVDSS", xGasData(lRow, 0))
'      Else
'         sSQLValues = sSQLValues & ",NULL"
'      End If
'      If Err.Number <> 0 Then
'         sSQLValues = sSQLValues & ",NULL"
'      End If
'      On Error Resume Next
'      If xGasData(lRow, 1) <> "" Then
'         sSQLValues = sSQLValues & "," & cu.storeY(sTable, "FSIP_psia", xGasData(lRow, 1))
'      Else
'         sSQLValues = sSQLValues & ",NULL"
'      End If
'      If Err.Number <> 0 Then
'         sSQLValues = sSQLValues & ",NULL"
'      End If
'      On Error Resume Next
'      If xGasData(lRow, 2) <> "" Then
'         sSQLValues = sSQLValues & "," & cu.storeY(sTable, "Hydrostatic_After_psia", xGasData(lRow, 2))
'      Else
'         sSQLValues = sSQLValues & ",NULL"
'      End If
'      If Err.Number <> 0 Then
'         sSQLValues = sSQLValues & ",NULL"
'      End If
'      On Error GoTo 0
      
      sSQLValues = sSQLValues & ") "
      
      'sSQL = "INSERT INTO Wireline_Pressure_Data_Table " & sSQLColumns & "VALUES " & sSQLValues
      sSQL = "INSERT INTO " & StdFuncs.DataTable & sSQLColumns & " VALUES " & sSQLValues
      
      RWEB_Open
      On Error GoTo err_handler
      g_Conn.Execute sSQL
   Next

   Unload Me
   
exit_sub:
   Screen.MousePointer = vbDefault
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdOK_Click()"
   Resume exit_sub
End Sub

Private Sub cmdOK_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   ResetCueText
End Sub

Private Sub cmdPaste_Click()

   Screen.MousePointer = vbHourglass
   
   GetDataFromPaste
   
   fraMappableData.Enabled = True
   fraMappableData.Visible = True
   shpCue.Visible = True
   lblCue.Enabled = True
   lblCue.Visible = True
   ListView1.Enabled = True
   ListView1.Visible = True
   
   Frame1.Enabled = True
   Frame1.Visible = True
   tdbgPasteData.Enabled = True
   tdbgPasteData.Visible = True
   TDBGrid1.Enabled = True
   TDBGrid1.Visible = True
   
   lblFirstStep.Enabled = False
   lblFirstStep.Visible = False
   shpFirstStep.Visible = False
   shpFirstStepShadow.Visible = False
   
   On Error Resume Next
   tdbgPasteData.Row = 0
   tdbgPasteData.Col = 0
   tdbgPasteData.SetFocus
   tdbgPasteData.Col = 1
   DoEvents
   tdbgPasteData.Col = 0
   DoEvents
   
'   tdbgPasteData.SelBookmarks.Add 0
   
   Screen.MousePointer = vbDefault

End Sub




Public Sub Init()
Dim colDef As CFieldDef
Dim oItem As ListItem

'   Set colColumnDefs = New Collection
   

'Stay away from lookup fields at this stage
'   AddColumnDef "Pretest_Result", "Pretest Result", False, False, True, 50

   Me.Caption = StdFuncs.PasteCaption & " from Clipboard"
   
   'sCueText = lblCue.Caption
   sCueText = "Click Mappable Data item (above), then drag to appropriate "
   sCueText = sCueText & StdFuncs.PasteCaption '"Pressure Data"
   sCueText = sCueText & " column (right) to map."
   'lblCue.Caption = sCueText
   
   'Copy your Pressure Data to the Clipboard and click on the Paste from Clipboard button to continue.
   lblFirstStep.Caption = "Copy your " & StdFuncs.PasteCaption
   lblFirstStep.Caption = lblFirstStep.Caption & " to the Clipboard and click on the Paste from Clipboard button to continue."
   
   Frame1.Caption = StdFuncs.PasteCaption & " (Pasted)"
   
   ListView1.View = lvwList
   ListView1.View = lvwReport
   ListView1.ListItems.Clear
   ListView1.ColumnHeaders.Clear
   ListView1.HideColumnHeaders = True
   Set ListView1.SmallIcons = ImageList_14h
   ListView1.ColumnHeaders.Add
   For Each colDef In StdFuncs.FieldDefs 'colColumnDefs
      Set oItem = ListView1.ListItems.Add(, , colDef.FriendlyName) ', , "imgAttribute")
      
      On Error Resume Next
      oItem.SmallIcon = "imgAttribute"
      On Error GoTo 0
      oItem.Tag = "imgAttribute"
   Next
   ListView1.OLEDragMode = ccOLEDragAutomatic
   ListView1.FullRowSelect = True
   ListView1.HideSelection = False
   ListView1.LabelEdit = lvwManual
   
   'Hide controls
   fraMappableData.Enabled = False
   fraMappableData.Visible = False
   shpCue.Visible = False
   lblCue.Enabled = False
   lblCue.Visible = False
   ListView1.Enabled = False
   ListView1.Visible = False
   
   Frame1.Enabled = False
   Frame1.Visible = False
   tdbgPasteData.Enabled = False
   tdbgPasteData.Visible = False
   TDBGrid1.Enabled = False
   TDBGrid1.Visible = False
   
   'Show initial instruction
   lblFirstStep.Enabled = True
   lblFirstStep.Visible = True

End Sub


Private Sub cmdPaste_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   ResetCueText
End Sub

Private Sub Form_Load()
Dim sSQL As String
Dim sCap As String
Dim rs As ADODB.Recordset
Dim i As Integer
      
   On Error GoTo err_handler
   
'   sCueText = lblCue.Caption
'
'   Set cu = New PDSIUOM.uom
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load cu.ConnectionString, Cur_DisplayUnit
'
'   Set cuSI = New PDSIUOM.uomsi
'   cuSI.ConnectionString = cnRweb.ConnectionString
'   cuSI.Load cuSI.ConnectionString

   Init

'   Me.Icon = mdiGeois.Icon
   'Me.MinButton = False
   
   dblGapX = (Screen.TwipsPerPixelX * 8)
   dblGapY = (Screen.TwipsPerPixelY * 8)
   
   If mStartWidth < FORM_MIN_WIDTH Then
      mStartWidth = FORM_MIN_WIDTH
   End If
   If mStartHeight < FORM_MIN_HEIGHT Then
      mStartHeight = FORM_MIN_HEIGHT
   End If
   
   
   Me.Width = mStartWidth
   Me.Height = mStartHeight
'   Me.Width = mdiGeois.Width * 0.9
'   Me.Height = mdiGeois.Height * 0.9
   
   If App.LogMode Then
      HookLimitSize Me.hwnd, FORM_MIN_WIDTH, FORM_MIN_HEIGHT
   End If
   
'   DataChanged = False
   Screen.MousePointer = vbHourglass
   
   'Setup array of field names for the numerica data types

   Do While tdbgPasteData.Columns.Count > 0
      tdbgPasteData.Columns.Remove 0
   Loop

   tdbgPasteData.AllowColSelect = False
   TDBGrid1.AllowColSelect = False
   
   
   'GetGasData
   'GetDataFromPaste
    
  ' cmdDeleteAll.Enabled = bWriteOK
    
   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")
    
    
exit_sub:
  Exit Sub

err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume exit_sub
  Resume
End Sub

'Private Sub SetupGridRecordSet(Optional RecordId As String = "")
'    Dim sSQL As String
'
'    'Make sure connection is ok
'    RWEB_Open
'
'    'Clear Recordset if it is already set
'    Set rsData = Nothing
'
'
'    sSQL = "SELECT tblMLGasData.LagDepthMD, tblMLGasData.TotalGas, tblMLGasData.C1, " & _
'            "tblMLGasData.C2, tblMLGasData.C3, tblMLGasData.iC4, tblMLGasData.nC4, " & _
'            "tblMLGasData.iC5 , tblMLGasData.nC5 " & _
'            "FROM (tblSideTrack INNER JOIN tblMLGasData ON tblSideTrack.HoleID = tblMLGasData.HoleID) " & _
'            "WHERE (tblMLGasData.HoleID = " & SqlChar(HoleId) & ") " & _
'            "ORDER BY tblMLGasData.LagDepthMD"
'
'
'
'    tdbgPasteData.HoldFields
'    tdbgPasteData.ClearFields
'
'    Set rsData = New ADODB.Recordset
'    rsData.CursorLocation = adUseClient
'    rsData.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'    Set rsData.ActiveConnection = Nothing
'    RWEB_Close
'
'    MaxRow = rsData.RecordCount
'    MaxCol = 17
'    tdbgPasteData.Rebind
'    If MaxRow > 0 Then
'        If RecordId <> "" Then
'            rsData.MoveFirst
'            rsData.Find "MLDAuto = " & SqlChar(RecordId)
'            If rsData.EOF Then rsData.MoveLast
'
'        Else
'            rsData.MoveLast
'        End If
'        tdbgPasteData.Bookmark = MakeBookmark(rsData.AbsolutePosition)
'    End If
'
'End Sub


Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   ResetCueText
End Sub

Private Sub Form_OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
   Effect = vbDropEffectNone
   ResetCueText
End Sub

Private Sub Form_Resize()

'List1.OLEDragMode = 1
   If Me.WindowState = vbMinimized Then
      Exit Sub
   End If
'Debug.Print Me.Height
   If Not App.LogMode Then
      If Me.Width < FORM_MIN_WIDTH Then
         Me.Width = FORM_MIN_WIDTH
      End If
      If Me.Height < FORM_MIN_HEIGHT Then '7455 Then
         Me.Height = FORM_MIN_HEIGHT '7455
      End If
   End If

   'Center first step in the form
   shpFirstStep.Left = (Me.ScaleWidth / 2) - (shpFirstStep.Width / 2)
   shpFirstStep.Top = (Me.ScaleHeight / 2) - (shpFirstStep.Height / 2)
   shpFirstStepShadow.Move shpFirstStep.Left + (Screen.TwipsPerPixelX * 2), shpFirstStep.Top + (Screen.TwipsPerPixelY * 2)
   
   lblFirstStep.Move shpFirstStep.Left + (Screen.TwipsPerPixelX * 8), shpFirstStep.Top + (Screen.TwipsPerPixelY * 8)
   'lblFirstStep.Left = (Me.ScaleWidth / 2) - (lblFirstStep.Width / 2)
   'lblFirstStep.Top = (Me.ScaleHeight / 2) - (lblFirstStep.Height / 2)
   
   shpCue.Left = dblGapX
   shpCue.Top = Me.ScaleHeight - shpCue.Height - (Screen.TwipsPerPixelY * 2)
   
   lblCue.Move shpCue.Left + (Screen.TwipsPerPixelX * 6), shpCue.Top + (Screen.TwipsPerPixelY * 8)
   'lblCue.Top = cmdClose.Top - lblCue.Height
   'lblCue.Top = Me.ScaleHeight - lblCue.Height - (Screen.TwipsPerPixelY * 2)
   'lblCue.Top = shpCue.Top + (Screen.TwipsPerPixelY * 8)
   
   cmdClose.Left = Me.ScaleWidth - cmdClose.Width - dblGapX
   cmdClose.Top = Me.ScaleHeight - cmdClose.Height - dblGapY

   cmdOK.Left = cmdClose.Left - cmdOK.Width - dblGapX
   cmdOK.Top = cmdClose.Top

   'cmdExport.Left = Me.ScaleWidth - (cmdExport.Width + cmdClose.Width) - (Screen.TwipsPerPixelX * 20)
   'cmdExport.Top = Me.ScaleHeight - cmdExport.Height - (Screen.TwipsPerPixelY * 8)

'   cmdDeleteAll.Left = dblGapX
'   cmdDeleteAll.Top = cmdClose.Top



'   lblMapData.Top = dblGapY
'   lblMapData.Left = dblGapX
   fraMappableData.Top = dblGapY
   fraMappableData.Left = dblGapX
   'fraMappableData.Height = cmdClose.Top - fraMappableData.Top - lblCue.Height - (dblGapY * 1)
   'fraMappableData.Height = cmdClose.Top - (dblGapY * 2)

   fraMappableData.Height = shpCue.Top - (dblGapY * 1)
   
   

'   List1.Left = dblGapX
'   List1.Top = lblMapData.Top + lblMapData.Height + (Screen.TwipsPerPixelY * 2) 'dblGapY
'   List1.Height = cmdClose.Top - List1.Top - lblCue.Height - (dblGapY * 1)
   'List1.Height = cmdClose.Top - (dblGapY * 2)

   If ListView1.ColumnHeaders.Count > 0 Then
      ListView1.ColumnHeaders(1).Width = ListView1.Width - (Screen.TwipsPerPixelX * 5)
   End If
   
   ListView1.Left = dblGapX
   'ListView1.Top = lblMapData.Top + lblMapData.Height + (Screen.TwipsPerPixelY * 2) 'dblGapY
   ListView1.Top = (dblGapY * 2)
   'ListView1.Height = cmdClose.Top - ListView1.Top - lblCue.Height - (dblGapY * 1)
   ListView1.Height = fraMappableData.Height - (dblGapY * 3)

'   ListView1.Width = List1.Width
'   List1.Enabled = False
   
   
   
   Frame1.Top = dblGapY
   'Frame1.Left = dblGapX
   'Frame1.Left = ListView1.Left + ListView1.Width + dblGapX
   Frame1.Left = fraMappableData.Left + fraMappableData.Width + dblGapX
   Frame1.Width = Me.ScaleWidth - Frame1.Left - dblGapX
   'Frame1.Height = cmdClose.Top - (dblGapY * 2)
   Frame1.Height = fraMappableData.Height
   'Frame1.Left = (Screen.TwipsPerPixelX * 8)
   
   TDBGrid1.Left = dblGapX
   TDBGrid1.Top = (dblGapY * 2)
   TDBGrid1.Width = Frame1.Width - (dblGapX * 2)
   'tdbgPasteData.Height = Frame1.Height - (dblGapY * 3)
   
   tdbgPasteData.Left = dblGapX
   tdbgPasteData.Top = TDBGrid1.Top + TDBGrid1.Height - (Screen.TwipsPerPixelY * 3) '(dblGapY * 2)
   tdbgPasteData.Width = Frame1.Width - (dblGapX * 2)
   tdbgPasteData.Height = Frame1.Height - tdbgPasteData.Top - dblGapY ' (dblGapY * 3)

'   cmdPaste.Left = cmdDeleteAll.Left + cmdDeleteAll.Width + dblGapX
   'cmdPaste.Left = Frame1.Left
   cmdPaste.Left = (Me.ScaleWidth / 2) - (cmdPaste.Width / 2)    'Center it
   cmdPaste.Top = cmdClose.Top
   
End Sub

Private Sub Form_Terminate()
'   Set cu = Nothing
'   Set cuSI = Nothing
   Set xGasData = Nothing
   Set xHdr = Nothing
   Set rsData = Nothing
End Sub


Private Sub Form_Unload(Cancel As Integer)
   Unhook
End Sub

Private Sub GetDataFromPaste()
Dim sBuff As String
Dim sLinArr() As String
Dim sColArr() As String
Dim lLines As Long
Dim lCols As Long
Dim sTxt As String
Dim lMaxCols As Long
Dim lMaxLines As Long
Dim oCol As TrueDBGrid60.Column
Dim oItem As ListItem
Dim oColDef As CFieldDef
Dim oColHdr As TrueDBGrid60.Column

   'Clear grid
   Do While tdbgPasteData.Columns.Count > 0
      tdbgPasteData.Columns.Remove 0
   Loop
      
   Do While TDBGrid1.Columns.Count > 0
      TDBGrid1.Columns.Remove 0
   Loop
      
   'Clear mappings
   For Each oItem In ListView1.ListItems
      oItem.SmallIcon = "imgAttribute"
   Next
      
   For Each oColDef In StdFuncs.FieldDefs ' colColumnDefs
      oColDef.MapColumnNo = -1
   Next
   
   Set xGasData = New XArrayDB
   Set xHdr = New XArrayDB
   
   If Clipboard.GetFormat(vbCFText) = True Then
      'Text1.SelText = Clipboard.GetText()
      sBuff = Clipboard.GetText()
      
      sLinArr = Split(sBuff, vbCrLf)
      lMaxLines = UBound(sLinArr)
      
      'PreProcess to get max columns
      For lLines = 0 To UBound(sLinArr)
         sColArr = Split(sLinArr(lLines), vbTab)
         lCols = UBound(sColArr)
         If lCols > lMaxCols Then
            lMaxCols = lCols
         End If
      Next
      
      If lMaxLines > 0 Then
         xGasData.ReDim 0, lMaxLines - 1, 0, lMaxCols
      Else
         xGasData.ReDim 0, lMaxLines, 0, lMaxCols
      End If
      
      xHdr.ReDim 0, lMaxLines, 0, lMaxCols
      
'      sTxt = "Lines: " & UBound(sLinArr) & vbCrLf
      For lLines = 0 To lMaxLines
         'Text1.SelText = sLinArr(lLines) & vbCrLf '& sBuff
         sColArr = Split(sLinArr(lLines), vbTab)
      
         For lCols = 0 To UBound(sColArr)
'            sTxt = sTxt & sColArr(lCols) & vbTab   '& sBuff

            On Error Resume Next
            xGasData.value(lLines, lCols) = sColArr(lCols)
            On Error GoTo 0
         Next
      
'         sTxt = sTxt & vbCrLf  '& sBuff
      
      Next
      
      Do While tdbgPasteData.Columns.Count <= lMaxCols
         Set oCol = tdbgPasteData.Columns.Add(tdbgPasteData.Columns.Count)  '+ 1
         Set oColHdr = TDBGrid1.Columns.Add(TDBGrid1.Columns.Count)  '+ 1
         
         'oCol.Caption = "Column " & Format$(tdbgPasteData.Columns.Count, "0")
         'oCol.Caption = Format$(tdbgPasteData.Columns.Count, "0")
         oCol.Width = 1200
         oCol.Visible = True
      
         oColHdr.Caption = Format$(TDBGrid1.Columns.Count, "0")
         oColHdr.Width = 1200
         oColHdr.Visible = True
      
      Loop
   
      TDBGrid1.Array = xHdr
      TDBGrid1.ReBind
      
      tdbgPasteData.Array = xGasData
      tdbgPasteData.ReBind
   
   
'      Text1.SelText = sTxt
   End If

exit_sub:
   Exit Sub

err_handler:
   Resume Next
End Sub



Private Sub fraMappableData_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   ResetCueText
End Sub


Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   ResetCueText
End Sub

Private Sub ListView1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   'SetCueText = "Over the Listview"
   ResetCueText
End Sub

Private Sub ListView1_OLEStartDrag(Data As MSComctlLib.DataObject, AllowedEffects As Long)
   AllowedEffects = vbDropEffectCopy
   'Data.SetData List1.List(List1.ListIndex)
   Data.SetData ListView1.SelectedItem.Index ' .ListIndex
   'Data = List1.List(List1.ListIndex)
   
   tdbgPasteData.OLEDropMode = dbgOLEDropManual
   TDBGrid1.OLEDropMode = dbgOLEDropManual
End Sub

Private Sub tdbgPasteData_AfterDelete()
'Stop
End Sub

Private Sub tdbgPasteData_BeforeDelete(Cancel As Integer)
'Stop
End Sub

Private Sub tdbgPasteData_ClassicDelete(Bookmark As Variant)
'Stop
End Sub

Private Sub tdbgPasteData_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
   TDBGrid1.Columns(ColIndex).Width = tdbgPasteData.Columns(ColIndex).Width
End Sub

Private Sub tdbgPasteData_DblClick()
Dim AltUOM As frmAlternateUOM
Dim lVar As Long
Dim tmpColDef As CFieldDef
Dim lGridCol As Long
Dim sDataField As String

   lGridCol = tdbgPasteData.ColContaining(sMouseX)

   If lGridCol > -1 Then
      If tdbgPasteData.PointAt(sMouseX, sMouseY) = dbgAtColumnHeader Then

         'Set UOM Properties - Double click on UOM
         lVar = -1
         For Each tmpColDef In StdFuncs.FieldDefs ' colColumnDefs
            lVar = lVar + 1
            If tmpColDef.MapColumnNo = lGridCol Then
               If tmpColDef.HasUOM Then
                  Screen.MousePointer = vbHourglass
                  DoEvents
                  sDataField = tmpColDef.DataName
                  Set AltUOM = New frmAlternateUOM
                  AltUOM.sDisplayUOM = tmpColDef.UnitName
                  AltUOM.sAltUOM = tmpColDef.AltUnitName
                  'AltUOM.LoadUOMList "Wireline_Pressure_Data_Table", sDataField
                  AltUOM.LoadUOMList StdFuncs.DataTable, sDataField
                  'Screen.MousePointer = vbDefault
                  AltUOM.Show vbModal, Me
                  If AltUOM.bReturnOK Then
                     tmpColDef.AltUnitName = AltUOM.sAltUOM
                     tdbgPasteData.Columns(lGridCol).Caption = tmpColDef.AltUnitName
                  End If
               End If
            End If
         Next
      End If
   End If

exit_sub:
   ReleaseObject AltUOM
   Screen.MousePointer = vbDefault
   Exit Sub
End Sub

Private Sub tdbgPasteData_Error(ByVal DataError As Integer, Response As Integer)
'Stop
End Sub

Private Sub tdbgPasteData_KeyDown(KeyCode As Integer, Shift As Integer)
Debug.Print KeyCode
End Sub

Private Sub tdbgPasteData_KeyPress(KeyAscii As Integer)
'Debug.Print KeyAscii
End Sub

Private Sub tdbgPasteData_LeftColChange(ByVal SplitIndex As Integer)
   TDBGrid1.Splits(SplitIndex).LeftCol = tdbgPasteData.LeftCol
End Sub

Private Sub tdbgPasteData_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   sMouseX = X
   sMouseY = Y
End Sub

Private Sub tdbgPasteData_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim lGridCol As Long

   lGridCol = tdbgPasteData.ColContaining(X)

'   If lGridCol > -1 Then
   If tdbgPasteData.PointAt(X, Y) = dbgAtColumnHeader Then
      If (lGridCol > -1) Then
         If tdbgPasteData.Columns(lGridCol).Caption <> "" Then  'Make sure on UOM
            'tdbgPasteData.MousePointer = dbgMPUpArrow
            tdbgPasteData.MousePointer = dbgMPUpArrow
            SetCueText "Double click here to change UOM"
         Else
            tdbgPasteData.MousePointer = dbgMPDefault
            ResetCueText
         End If
      Else
         tdbgPasteData.MousePointer = dbgMPDefault
         ResetCueText
      End If
   Else
      tdbgPasteData.MousePointer = dbgMPDefault
      ResetCueText
   End If

End Sub

Private Sub tdbgPasteData_OLEDragDrop(ByVal Data As TrueDBGrid60.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
'MsgBox X & "," & Y
Dim idxCol As Long
Dim lVar As Long
Dim colDef As CFieldDef
Dim sDragData As String
Dim tmpColDef As CFieldDef
Dim sCap As String

   idxCol = -1
   
   'Find drop column
   
'   For lVar = 0 To (tdbgPasteData.Columns.Count - 1)
'      If tdbgPasteData.Columns(lVar).Left <= X And ((tdbgPasteData.Columns(lVar).Left + tdbgPasteData.Columns(lVar).Width) >= X) Then
'         idxCol = lVar
'         tdbgPasteData.Columns(idxCol).Caption = Data.GetData(vbCFText)
'      End If
'   Next
   
   'Find drop column
   idxCol = tdbgPasteData.ColContaining(X)
   If idxCol >= 0 Then
      sDragDropData = Data.GetData(vbCFText)
      DropInCol idxCol
   End If
   
exit_sub:
   Exit Sub
End Sub

Private Sub tdbgPasteData_OLEDragOver(ByVal Data As TrueDBGrid60.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
Dim idxCol As Long
   idxCol = tdbgPasteData.ColContaining(X)
   If idxCol >= 0 Then
'      tdbgPasteData.Col = idxCol
'      tdbgPasteData.Splits(0).SelStartCol = idxCol
'      tdbgPasteData.Splits(0).SelEndCol = idxCol
      SelectCol idxCol

   End If

   If State = vbLeave Or idxCol < 0 Then
      ResetCueText
      tdbgPasteData.Splits(0).ClearSelCols
      TDBGrid1.Splits(0).ClearSelCols
   End If
End Sub

Private Sub SelectCol(ByVal idxCol As Long)
   'tdbgPasteData.Col = idxCol
   tdbgPasteData.Splits(0).SelStartCol = idxCol
   tdbgPasteData.Splits(0).SelEndCol = idxCol
   
   'TDBGrid1.Col = idxCol
   TDBGrid1.Splits(0).SelStartCol = idxCol
   TDBGrid1.Splits(0).SelEndCol = idxCol

   SetCueText "Release mouse button to drop Mappable Data here"

End Sub


Private Sub DropInCol(ByVal idxCol As Long)
Dim lVar As Long
Dim colDef As CFieldDef
Dim tmpColDef As CFieldDef
Dim sCap As String

   On Error Resume Next
   'Set colDef = colColumnDefs(CLng(sDragDropData))  ' + 1) 'Add 1 if using ListBox
   Set colDef = StdFuncs.FieldDefs(CLng(sDragDropData))   ' + 1) 'Add 1 if using ListBox
   If Err.Number <> 0 Then
      GoTo exit_sub
   End If
   'tdbgPasteData.Columns(idxCol).Caption = colDef.FriendlyName
   tdbgPasteData.Columns(idxCol).Caption = colDef.UnitName 'AltUnitName
'      tdbgPasteData.Columns(idxCol).HeadingStyle.BackColor = vbHighlight
'      tdbgPasteData.Columns(idxCol).HeadingStyle.ForeColor = vbHighlightText
   tdbgPasteData.Splits(0).ClearSelCols
   
   'Heading grid
   TDBGrid1.Columns(idxCol).Caption = colDef.Heading 'FriendlyName
'      TDBGrid1.Columns(idxCol).HeadingStyle.BackColor = vbHighlight
'      TDBGrid1.Columns(idxCol).HeadingStyle.ForeColor = vbHighlightText
   TDBGrid1.Splits(0).ClearSelCols
   
   On Error GoTo 0
   
   'Check to see if this table column mapped already to different Mappable Data
   'If so then reset that mapping
   
   lVar = -1
   For Each tmpColDef In StdFuncs.FieldDefs 'colColumnDefs
      lVar = lVar + 1
      If tmpColDef.MapColumnNo = idxCol Then
         tmpColDef.MapColumnNo = -1
         tmpColDef.AltUnitName = tmpColDef.UnitName   'Restore unit if changed
         ListView1.ListItems(lVar + 1).SmallIcon = "imgAttribute"
         
      End If
   Next
   
   'Check to see if this mappable data column already linked to different grid column
   'If so then reset that mapping
   If colDef.MapColumnNo <> -1 Then
      tdbgPasteData.Columns(colDef.MapColumnNo).Caption = "" 'tdbgPasteData.Columns(colDef.MapColumnNo).ColIndex + 1
'         tdbgPasteData.Columns(colDef.MapColumnNo).HeadingStyle.BackColor = vbButtonFace
'         tdbgPasteData.Columns(colDef.MapColumnNo).HeadingStyle.ForeColor = vbButtonText
      
      TDBGrid1.Columns(colDef.MapColumnNo).Caption = tdbgPasteData.Columns(colDef.MapColumnNo).ColIndex + 1
'         TDBGrid1.Columns(colDef.MapColumnNo).HeadingStyle.BackColor = vbButtonFace
'         TDBGrid1.Columns(colDef.MapColumnNo).HeadingStyle.ForeColor = vbButtonText
      
      colDef.MapColumnNo = -1
      colDef.AltUnitName = colDef.UnitName   'Restore unit if changed
   End If
   
   'This is the mapping to the table column number
   colDef.MapColumnNo = idxCol
   
   cmdOK.Enabled = True
   
'Set ListView1.SmallIcons = ImageList1
   On Error Resume Next
   ListView1.ListItems(CLng(sDragDropData)).SmallIcon = "imgAttributeTicked"
   ListView1.ListItems(CLng(sDragDropData)).Tag = "imgAttributeTicked"
   'ListView1.ListItems(idxCol).Icon = 1 '"imgAttributeTicked"
   
   'tdbgPasteData.Columns(idxCol).TableName = colDef.DataName
   
   On Error Resume Next
   tdbgPasteData.SetFocus
   
exit_sub:
   Exit Sub
End Sub

Private Sub tdbgPasteData_SelChange(Cancel As Integer)
'Debug.Print "selchange"

   On Error Resume Next
   tdbgPasteData.SetFocus

End Sub

Private Sub tdbgPasteData_UnboundDeleteRow(Bookmark As Variant)
'Stop
End Sub

Private Sub TDBGrid1_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
   tdbgPasteData.Columns(ColIndex).Width = TDBGrid1.Columns(ColIndex).Width
End Sub

Private Sub TDBGrid1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   ResetCueText
End Sub

Private Sub TDBGrid1_OLEDragDrop(ByVal Data As TrueDBGrid60.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim idxCol As Long

   idxCol = -1
   
   'Find drop column
   idxCol = TDBGrid1.ColContaining(X)
   If idxCol >= 0 Then
      sDragDropData = Data.GetData(vbCFText)
      DropInCol idxCol
   End If
   
exit_sub:
   Exit Sub
End Sub

Private Sub TDBGrid1_OLEDragOver(ByVal Data As TrueDBGrid60.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
Dim idxCol As Long
   idxCol = TDBGrid1.ColContaining(X)
   If idxCol >= 0 Then
'      tdbgPasteData.Col = idxCol
'      tdbgPasteData.Splits(0).SelStartCol = idxCol
'      tdbgPasteData.Splits(0).SelEndCol = idxCol
      SelectCol idxCol
      
   End If
   
   If State = vbLeave Or idxCol < 0 Then
      ResetCueText
      tdbgPasteData.Splits(0).ClearSelCols
      TDBGrid1.Splits(0).ClearSelCols
   End If
   
End Sub
