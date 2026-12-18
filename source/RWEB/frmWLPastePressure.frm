VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmWLPastePressure 
   Caption         =   "Pressure Data From Clipboard"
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
   Begin MSComctlLib.ImageList ImageList_16h 
      Left            =   390
      Top             =   5760
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPastePressure.frx":0000
            Key             =   "imgAttribute"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPastePressure.frx":0112
            Key             =   "imgAttributeTicked"
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdPaste 
      Caption         =   "Paste from Clipboard"
      Height          =   525
      Left            =   3810
      Picture         =   "frmWLPastePressure.frx":0224
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   5880
      UseMaskColor    =   -1  'True
      Width           =   2115
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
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
      Caption         =   "Pressure Data (Pasted)"
      Height          =   2895
      Left            =   3870
      TabIndex        =   0
      Top             =   2130
      Width           =   7065
      Begin TrueDBGrid80.TDBGrid tdbgPasteData 
         Height          =   1635
         Left            =   150
         OleObjectBlob   =   "frmWLPastePressure.frx":0326
         TabIndex        =   1
         Top             =   930
         Width           =   6795
      End
      Begin TrueDBGrid80.TDBGrid TDBGrid1 
         Height          =   480
         Left            =   150
         OleObjectBlob   =   "frmWLPastePressure.frx":3FD5
         TabIndex        =   9
         Top             =   240
         Width           =   6765
      End
   End
   Begin MSComctlLib.ImageList ImageList_15h 
      Left            =   960
      Top             =   5760
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   15
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPastePressure.frx":7C7F
            Key             =   "imgAttribute"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPastePressure.frx":7D89
            Key             =   "imgAttributeTicked"
         EndProperty
      EndProperty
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
            Picture         =   "frmWLPastePressure.frx":7E93
            Key             =   "imgAttribute"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPastePressure.frx":7F95
            Key             =   "imgAttributeTicked"
         EndProperty
      EndProperty
   End
   Begin VB.Label lblCue 
      BackColor       =   &H80000018&
      Caption         =   "Click Mappable Data item (above), then drag to appropriate Pressure Data column (right) to map."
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
      Caption         =   "Copy your Pressure Data to the Clipboard and click on the Paste from Clipboard button to continue."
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
Attribute VB_Name = "frmWLPastePressure"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const FORM_MIN_WIDTH = 9420 '10995
Private Const FORM_MIN_HEIGHT = 8205
Private rsData As ADODB.Recordset
Private xGasData As XArrayDBObject.XArrayDB
Private dblGapX As Double
Private dblGapY As Double
Private cu As PDSIUOM.UOM
Public szLoggingRunID As String
Private colColumnDefs As Collection

Private cuSI As PDSIUOM.uomsi

Private sMouseX As Single
Private sMouseY As Single
Private xHdr As XArrayDBObject.XArrayDB
Private sDragDropData As String

Private sCueText As String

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


'   sSQLColumns = " (WPDAuto,WRAuto"
'   For lCol = 0 To xGasData.UpperBound(2)
'      sDataField = tdbgPasteData.Columns(lCol).Name
'      If sDataField <> "" Then
'         sSQLColumns = sSQLColumns & "," & sDataField
'      End If
'   Next
'   sSQLColumns = sSQLColumns & ") "
   
   sSQLColumns = " (WPDAuto,WRAuto"
   For Each tmpColDef In colColumnDefs
      If tmpColDef.MapColumnNo <> -1 Then
         sSQLColumns = sSQLColumns & "," & tmpColDef.DataName
      End If
   Next
   sSQLColumns = sSQLColumns & ") "


   sTable = "Wireline_Pressure_Data_Table"
   
   For lRow = 0 To xGasData.UpperBound(1)
      
      sSQLValues = " (" & SqlChar(CreateGUID)
      sSQLValues = sSQLValues & "," & SqlChar(szLoggingRunID)
      
      For Each tmpColDef In colColumnDefs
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
                           sSQLValues = sSQLValues & "," & Abs(cu.storeY(sTable, sDataField, sBuf))
                        Else
                           sSQLValues = sSQLValues & "," & cu.storeY(sTable, sDataField, sBuf)
                        End If
                     Else
                        If sDataField = "Pretest_Depth_TVDSS" Then
                           sSQLValues = sSQLValues & "," & Abs(cuSI.calcsi(sTable, sDataField, sBuf, tmpColDef.AltUnitName))
                        Else
                           sSQLValues = sSQLValues & "," & cuSI.calcsi(sTable, sDataField, sBuf, tmpColDef.AltUnitName)
                        End If
                     End If
                  Else
                     sSQLValues = sSQLValues & ",NULL"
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
                     sSQLValues = sSQLValues & ",NULL"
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
      
      sSQL = "INSERT INTO Wireline_Pressure_Data_Table " & sSQLColumns & "VALUES " & sSQLValues
      
      RWEB_Open
      On Error GoTo 0
      cnRweb.Execute sSQL
   Next

   Unload Me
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
   
   Screen.MousePointer = vbDefault

End Sub


Private Sub AddColumnDef(ByVal szDataName As String, ByVal szFriendlyName As String, ByVal bHasUOM As Boolean, ByVal bIsDate As Boolean, ByVal bIsText As Boolean, Optional ByVal nMaxLen As Long = 0, Optional ByVal bIsBool As Boolean = False)
Dim colDef As CFieldDef
Dim sCap As String
Dim sUOMLabel As String
Dim sCap2 As String

   Set colDef = New CFieldDef
   colDef.DataName = szDataName
   colDef.FriendlyName = szFriendlyName
   colDef.MapColumnNo = -1
   
   colDef.HasUOM = bHasUOM
   If bHasUOM Then
      sCap = szFriendlyName
      sUOMLabel = cu.Label("Wireline_Pressure_Data_Table", szDataName)
      colDef.UnitName = sUOMLabel
      colDef.AltUnitName = sUOMLabel
      sCap = Replace(sCap, "(x", "(" & sUOMLabel)
      colDef.FriendlyName = sCap
   End If
   
   sCap = colDef.FriendlyName
   sCap = Replace(sCap, "TVDxx", "TVD" & sElevationCode)
   colDef.FriendlyName = sCap
   
Dim iSubCap As Long

   sCap2 = ""
   iSubCap = InStr(1, sCap, "{")
   If iSubCap > 0 Then
      sCap2 = Mid$(sCap, iSubCap)
      
      If InStr(1, sCap2, "}") Then
         sCap2 = Mid$(sCap2, 1, InStr(1, sCap2, "}"))
      End If
      
      sCap = Mid$(sCap, 1, iSubCap - 1) + Mid$(sCap, iSubCap + Len(sCap2))
   End If
      
      'Take out UOM
      If InStr(1, sCap, "(") Then
         sCap = Mid$(sCap, 1, InStr(1, sCap, "(") - 1)
      End If
      
      sCap2 = Replace(sCap2, "{", "")
      sCap2 = Replace(sCap2, "}", "")
      
   
   colDef.Heading = sCap & sCap2
   
   colDef.FriendlyName = Replace(colDef.FriendlyName, "{", "")
   colDef.FriendlyName = Replace(colDef.FriendlyName, "}", "")
   
   colDef.IsDate = bIsDate
   colDef.IsText = bIsText
   colDef.MaxTextLen = nMaxLen
   colDef.IsBoolean = bIsBool
   
   colColumnDefs.Add colDef

   ReleaseObject colDef
End Sub


Private Sub Init()
Dim colDef As CFieldDef
Dim oItem As ListItem

   Set colColumnDefs = New Collection
   
   AddColumnDef "Pretest_Number", "Pretest Number", False, False, False
   AddColumnDef "Programmed_Number", "Prog. Number", False, False, False
   AddColumnDef "Mini_pretest_Number", "Mini Pretest Number", False, False, True, 5
   AddColumnDef "Pretest_Depth_MD", "Pretest Depth (x {MD})", True, False, False
   AddColumnDef "Programmed_Depth_MD", "Prog. Depth (x {MD})", True, False, False
   AddColumnDef "Pretest_Depth_TVDSS", "Pretest Depth (x {TVDxx})", True, False, False
   AddColumnDef "Programmed_depth_TVDSS", "Prog. Depth (x {TVDxx})", True, False, False
   AddColumnDef "Set_Time", "Set Time", False, True, False
   AddColumnDef "Hydrostatic_before_psia", "Hydrostatic Before (x{a})", True, False, False
   AddColumnDef "Hydrostatic_Before_psig", "Hydrostatic Before (x{g})", True, False, False
   AddColumnDef "Start_DD_Time", "Start Draw Down Time", False, True, False
   AddColumnDef "Draw_Down_Volume", "Draw Down Volume (x)", True, False, False
   AddColumnDef "IFP_psia", "IFP (x{a})", True, False, False
   AddColumnDef "Time_Fill_up", "Time Fill Up", False, True, False
   AddColumnDef "FFP_psia", "FFP (x{a})", True, False, False
   AddColumnDef "ISIP_psia", "ISIP (x{a})", True, False, False
   AddColumnDef "Start_Shut_in_Time", "Start Shut in Time", False, True, False
   AddColumnDef "FSIP_psia", "FSIP (x{a})", True, False, False
   AddColumnDef "End_Shut_in_Time", "End Shut in Time", False, True, False
   AddColumnDef "Gauge_Temperature", "Gauge Temp. (x)", True, False, False
   AddColumnDef "Hydrostatic_After_psia", "Hydrostatic After (x{a})", True, False, False
   AddColumnDef "Hydrostatic_After_psig", "Hydrostatic After (x{g})", True, False, False
   AddColumnDef "Mobility", "Mobility (x)", True, False, False
   AddColumnDef "Comments", "Comments", False, False, True, 0
   AddColumnDef "Sample_Taken", "Sample Taken", False, False, False, bIsBool:=True
   AddColumnDef "Gas_Point", "Gas Point", False, False, False, bIsBool:=True
   AddColumnDef "Oil_Point", "Oil Point", False, False, False, bIsBool:=True
   AddColumnDef "Water_Point", "Water Point", False, False, False, bIsBool:=True
   AddColumnDef "Outlier_Point", "Outlier Point", False, False, False, bIsBool:=True
   AddColumnDef "Start_Pumpout_Time", "Start Pumpout Time", False, True, False
   AddColumnDef "End_Pumpout_Time", "End Pumpout Time", False, True, False
   AddColumnDef "Minimum_Pressure_psia", "Minimum Pressure (x{a})", True, False, False
   AddColumnDef "Volume_Pumped", "Volume Pumped (x)", True, False, False
   AddColumnDef "OFA_Colour", "OFA Colour", False, False, True, 1
   AddColumnDef "OFA_Fluid_Type", "OFA Fluid Type", False, False, True, 1
   AddColumnDef "Resistivity_Initial", "Resistivity Initial (x)", True, False, False
   AddColumnDef "Resistivity_End", "Resistivity End (x)", True, False, False
   AddColumnDef "Variable_Throttle", "Variable Throttle", False, False, False, bIsBool:=True
   AddColumnDef "Throttle_setting", "Throttle Setting", False, False, False
   AddColumnDef "Open_To_Chamber_Time", "Open To Chamber Time", False, True, False
   AddColumnDef "Seal_Chamber_Time", "Seal Chamber Time", False, True, False

'Stay away from lookup fields at this stage
'   AddColumnDef "Pretest_Result", "Pretest Result", False, False, True, 50

   ListView1.View = lvwList
   ListView1.View = lvwReport
   ListView1.ListItems.Clear
   ListView1.ColumnHeaders.Clear
   ListView1.HideColumnHeaders = True
   Set ListView1.SmallIcons = ImageList_14h
   ListView1.ColumnHeaders.Add
   For Each colDef In colColumnDefs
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
   
   sCueText = lblCue.Caption
   
   Set cu = New PDSIUOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load cu.ConnectionString, Cur_DisplayUnit
   
   Set cuSI = New PDSIUOM.uomsi
   cuSI.ConnectionString = cnRweb.ConnectionString
   cuSI.Load cuSI.ConnectionString

   Init

   Me.Icon = mdiGeois.Icon
   'Me.MinButton = False
   
   dblGapX = (Screen.TwipsPerPixelX * 8)
   dblGapY = (Screen.TwipsPerPixelY * 8)
   
   Me.Width = mdiGeois.Width * 0.9
   Me.Height = mdiGeois.Height * 0.9
   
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
   ShowStatus ("Ready")
    
    
exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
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
Debug.Print Me.Height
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
   Set cu = Nothing
   Set cuSI = Nothing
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
Dim oCol As TrueDBGrid80.Column
Dim oItem As ListItem
Dim oColDef As CFieldDef
Dim oColHdr As TrueDBGrid80.Column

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
      
   For Each oColDef In colColumnDefs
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

            xGasData.Value(lLines, lCols) = sColArr(lCols)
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
   
      tdbgPasteData.Array = xGasData
      tdbgPasteData.Rebind
   
      TDBGrid1.Array = xHdr
      TDBGrid1.Rebind
   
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
         For Each tmpColDef In colColumnDefs
            lVar = lVar + 1
            If tmpColDef.MapColumnNo = lGridCol Then
               If tmpColDef.HasUOM Then
                  sDataField = tmpColDef.DataName
                  Set AltUOM = New frmAlternateUOM
                  AltUOM.sDisplayUOM = tmpColDef.UnitName
                  AltUOM.sAltUOM = tmpColDef.AltUnitName
                  AltUOM.LoadUOMList "Wireline_Pressure_Data_Table", sDataField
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
   Exit Sub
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

Private Sub tdbgPasteData_OLEDragDrop(ByVal Data As TrueDBGrid80.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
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

Private Sub tdbgPasteData_OLEDragOver(ByVal Data As TrueDBGrid80.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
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
   Set colDef = colColumnDefs(CLng(sDragDropData))  ' + 1) 'Add 1 if using ListBox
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
   For Each tmpColDef In colColumnDefs
      lVar = lVar + 1
      If tmpColDef.MapColumnNo = idxCol Then
         tmpColDef.MapColumnNo = -1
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
   End If
   
   'This is the mapping to the table column number
   colDef.MapColumnNo = idxCol
   
'Set ListView1.SmallIcons = ImageList1
   On Error Resume Next
   ListView1.ListItems(CLng(sDragDropData)).SmallIcon = "imgAttributeTicked"
   ListView1.ListItems(CLng(sDragDropData)).Tag = "imgAttributeTicked"
   'ListView1.ListItems(idxCol).Icon = 1 '"imgAttributeTicked"
   
   'tdbgPasteData.Columns(idxCol).TableName = colDef.DataName
   
exit_sub:
   Exit Sub
End Sub

Private Sub TDBGrid1_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
   tdbgPasteData.Columns(ColIndex).Width = TDBGrid1.Columns(ColIndex).Width
End Sub

Private Sub TDBGrid1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   ResetCueText
End Sub

Private Sub TDBGrid1_OLEDragDrop(ByVal Data As TrueDBGrid80.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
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

Private Sub TDBGrid1_OLEDragOver(ByVal Data As TrueDBGrid80.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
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
