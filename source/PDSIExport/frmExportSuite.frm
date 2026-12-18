VERSION 5.00
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Begin VB.Form frmExportSuite 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Export Wizard"
   ClientHeight    =   5610
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8490
   Icon            =   "frmExportSuite.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   8490
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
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
      TabIndex        =   4
      Top             =   0
      Width           =   8490
      Begin VB.Label lblExportStep 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Select Logging/Data Run"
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
         TabIndex        =   6
         Top             =   180
         Width           =   2190
      End
      Begin VB.Label lblExportInfo 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Select the logging/data run to be exported."
         Height          =   195
         Left            =   690
         TabIndex        =   5
         Top             =   420
         Width           =   3045
      End
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "< Back"
      Height          =   345
      Left            =   4500
      TabIndex        =   3
      Top             =   5010
      Width           =   1125
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   345
      Left            =   5640
      TabIndex        =   0
      Top             =   5010
      Width           =   1125
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   6900
      TabIndex        =   1
      Top             =   5010
      Width           =   1125
   End
   Begin TrueDBGrid60.TDBGrid dbgLoggingSuites 
      Height          =   3255
      Left            =   210
      OleObjectBlob   =   "frmExportSuite.frx":000C
      TabIndex        =   2
      Top             =   1290
      Width           =   8055
   End
End
Attribute VB_Name = "frmExportSuite"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public State As WizStateConstants
Public StdFuncs As PDSIExport.StdFunctions

Public LoggingRunID As String

Private stbl As String
Private fld As ADODB.Field

Dim fNames() As Variant
Dim fCols() As Variant
Dim FMT() As Variant

Dim xArr As XArrayDBObject.XArrayDB


Private Sub cmdBack_Click()
   State = wzBack
   Unload Me
End Sub


Private Sub cmdCancel_Click()
   State = wzCancel
   Unload Me
End Sub


Private Sub cmdNext_Click()
   'If StdFuncs.ExportModule = wzCoringDescriptions Then
   '   LoggingRunID = dbgLoggingSuites.Columns(0).Value
   'Else
      LoggingRunID = dbgLoggingSuites.Columns(7).Value
   'End If
   
   State = wzNext
   Unload Me
End Sub


Private Sub Form_Load()
Dim sSQL As String, Criteria As String
Dim sCap As String
Dim i As Integer
Dim rs As ADODB.Recordset
Dim X

   On Error GoTo err_handler
   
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
   
   State = wzCancel

' set units conversion object
  Set g_CU = New PDSIUOM.uom
  g_CU.ConnectionString = g_ConnectionString
  g_CU.Load g_ConnectionString, g_UnitStr


' UOM Conversion arrays:-

   If StdFuncs.ExportModule = wzCoringDescriptions Then
      fNames = Array("Start_Depth", "End_Depth")
      stbl = "Core_Header_Table"
 'SELECT Core_Date, C.Core_Number, C.FTAuto, C.ContractorTypeLinkID, C.Start_Depth, C.End_Depth,   Else
      dbgLoggingSuites.Columns(1).Caption = "Core Number"
      dbgLoggingSuites.Columns(2).Caption = "Formation"
      dbgLoggingSuites.Columns(3).Caption = "Contractor"
      dbgLoggingSuites.Columns(4).Caption = "Start Depth (x)"
      dbgLoggingSuites.Columns(5).Caption = "End Depth (x)"
      
      X = dbgLoggingSuites.Columns(2).Width + dbgLoggingSuites.Columns(3).Width
      dbgLoggingSuites.Columns(2).Width = X / 2
      dbgLoggingSuites.Columns(2).Alignment = dbgLeft
      dbgLoggingSuites.Columns(3).Width = X / 2
      dbgLoggingSuites.Columns(3).HeadAlignment = dbgCenter
   Else
      fNames = Array("Log_From_Depth", "Log_To_Depth")
      stbl = "Wireline_Run_Table"
   End If
  
  fCols = Array(4, 5)                   '..grid column fields
  FMT = Array("0.00", "0.00")           '..format decimals


  
  'frmSWCMain.Caption = sAppName & "  -  " & sWellName
  
   If StdFuncs.ExportModule = wzWirelinePressure Then
      sSQL = "SELECT Wireline_Header_Table.Dates, Wireline_Header_Table.Suite, " _
         & " Wireline_Run_Table.Run_Number, Wireline_Run_Table.Tool_String, " _
         & " Wireline_Run_Table.Log_From_Depth , Wireline_Run_Table.Log_To_Depth, " _
         & " Wireline_Header_Table.WHAuto, Wireline_Run_Table.WRAuto " _
         & " FROM Wireline_Header_Table INNER JOIN Wireline_Run_Table ON " _
         & "   Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto " _
         & " WHERE (Wireline_Header_Table.HoleID = " & SqlChar(g_HoleID) & ")"
      'sSQL = sSQL & " AND ((SELECT COUNT(Pretest_Number) FROM Wireline_Pressure_Data_Table "
      sSQL = sSQL & " AND ((SELECT COUNT(*) FROM Wireline_Pressure_Data_Table "
      sSQL = sSQL & "      WHERE Wireline_Pressure_Data_Table.WRAuto = Wireline_Run_Table.WRAuto) > 0)"
      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite, Wireline_Run_Table.Run_Number"
   End If
   
   If StdFuncs.ExportModule = wzSidewallCoring Then
      sSQL = " SELECT Wireline_Header_Table.Dates, Wireline_Header_Table.Suite, " _
         & " Wireline_Run_Table.Run_Number, Wireline_Run_Table.Tool_String, " _
         & " Wireline_Run_Table.Log_From_Depth , Wireline_Run_Table.Log_To_Depth, " _
         & " Wireline_Header_Table.WHAuto, Wireline_Run_Table.WRAuto " _
         & " FROM Wireline_Header_Table INNER JOIN Wireline_Run_Table ON " _
         & "   Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto " _
         & " WHERE (Wireline_Header_Table.HoleID = " & SqlChar(g_HoleID) & ")"
      'sSQL = sSQL & " AND ((SELECT COUNT(Shot_Number) FROM SWC_Shot_Table "
      sSQL = sSQL & " AND ((SELECT COUNT(*) FROM SWC_Shot_Table "
      sSQL = sSQL & "      WHERE SWC_Shot_Table.WRAuto = Wireline_Run_Table.WRAuto) > 0)"
      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite, Wireline_Run_Table.Run_Number"
   End If
   
   If StdFuncs.ExportModule = wzRotarySidewallCoring Then
      sSQL = " SELECT Wireline_Header_Table.Dates, Wireline_Header_Table.Suite, " _
         & " Wireline_Run_Table.Run_Number, Wireline_Run_Table.Tool_String, " _
         & " Wireline_Run_Table.Log_From_Depth , Wireline_Run_Table.Log_To_Depth, " _
         & " Wireline_Header_Table.WHAuto, Wireline_Run_Table.WRAuto " _
         & " FROM Wireline_Header_Table INNER JOIN Wireline_Run_Table ON " _
         & "   Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto " _
         & " WHERE (Wireline_Header_Table.HoleID = " & SqlChar(g_HoleID) & ")"
      'sSQL = sSQL & " AND ((SELECT COUNT(coreno) FROM tblMcores "
      sSQL = sSQL & " AND ((SELECT COUNT(*) FROM tblMcores "
      sSQL = sSQL & "      WHERE tblMcores.WRAuto = Wireline_Run_Table.WRAuto) > 0)"
      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite, Wireline_Run_Table.Run_Number"
   End If
   
   If StdFuncs.ExportModule = wzCoringDescriptions Then
      'sSQL = " SELECT C.CHAuto, C.HoleID, C.Core_Date, C.Seq, C.Core_Number, C.FTAuto, " _
         & " C.Core_Diameter, C.ContractorTypeLinkID, C.Hole_Size, C.Outer_Barrel_Length, " _
         & " C.Inner_Barrel_Type, C.Mud_Type, C.Mud_Weight, C.Start_Depth, C.End_Depth, " _
         & " C.ROP_Min, C.ROP_Max, C.ROP_Avg, C.Bit_Type, C.Recovery_Length, C.Comments " _
         & " FROM Core_Header_Table C " _
         & " WHERE C.HoleID=" & SqlChar(g_HoleID)
      sSQL = " SELECT Core_Date, C.Core_Number, LU_Formations.Formation_Name, LU_MasterContractors.ContractorName, C.Start_Depth, C.End_Depth, " _
         & " C.Core_Diameter, C.CHAuto, C.Hole_Size, C.Outer_Barrel_Length, " _
         & " C.Inner_Barrel_Type, C.Mud_Type, C.Mud_Weight,  " _
         & " C.ROP_Min, C.ROP_Max, C.ROP_Avg, C.Bit_Type, C.Recovery_Length, C.Comments "
         ' " FROM Core_Header_Table C "
      sSQL = sSQL & " FROM LU_ContractorTypeLink INNER JOIN " _
         & " LU_MasterContractors ON LU_ContractorTypeLink.ContractorID = LU_MasterContractors.ContractorID RIGHT OUTER JOIN " _
         & " Core_Header_Table C ON LU_ContractorTypeLink.ContractorTypeLinkID = C.ContractorTypeLinkID LEFT OUTER JOIN " _
         & " LU_Formations INNER JOIN " _
         & " Well_Formation_Tops_Table ON LU_Formations.FormationID = Well_Formation_Tops_Table.FormationID ON " _
         & " C.FTAuto = Well_Formation_Tops_Table.FTAuto "
      sSQL = sSQL & " WHERE C.HoleID=" & SqlChar(g_HoleID)
      sSQL = sSQL & " ORDER BY C.Core_Number"
   End If

   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
  
  
' try and locate a SWC run
'  If rs_LoggingSuite.RecordCount > 0 Then
'    Criteria = "(Tool_String LIKE '%MDT%') OR (Tool_String LIKE '%RCI%')"
'    rs_LoggingSuite.Filter = Criteria
'    If rs_LoggingSuite.RecordCount > 0 Then
'      rs_LoggingSuite.MoveLast
'      Criteria = "[WRAuto]='" & rs_LoggingSuite![WRAuto] & "'"
'      rs_LoggingSuite.Filter = ""
'      rs_LoggingSuite.MoveLast
'      rs_LoggingSuite.Find Criteria, 0, adSearchBackward
'      If rs_LoggingSuite.BOF Then rs_LoggingSuite.MoveFirst
'    Else
'      rs_LoggingSuite.Filter = ""
'    End If
'  End If
          
' setup grid
  dbgLoggingSuites.Columns(0).Merge = True
  dbgLoggingSuites.Columns(1).Merge = True
  
   Set xArr = New XArrayDBObject.XArrayDB
   xArr.ReDim 0, 0, 0, 7
   Do While xArr.Count(1) > 0
      xArr.DeleteRows 0
   Loop
  
   Do While Not rs.EOF
      xArr.AppendRows 1
      
      xArr.Value(xArr.UpperBound(1), 0) = Format(rs.Fields(0).Value, "Short Date")
      xArr.Value(xArr.UpperBound(1), 1) = rs.Fields(1).Value
      xArr.Value(xArr.UpperBound(1), 2) = rs.Fields(2).Value
      xArr.Value(xArr.UpperBound(1), 3) = rs.Fields(3).Value
            
      Set fld = rs.Fields(Getfld(4))
      X = g_CU.getX(stbl, fld.Name, fld.Value)
      xArr.Value(xArr.UpperBound(1), 4) = Format(X, Getfmt(4))
      
      Set fld = rs.Fields(Getfld(5))
      X = g_CU.getX(stbl, fld.Name, fld.Value)
      xArr.Value(xArr.UpperBound(1), 5) = Format(X, Getfmt(5))
      
      xArr.Value(xArr.UpperBound(1), 6) = rs.Fields(6).Value
      xArr.Value(xArr.UpperBound(1), 7) = rs.Fields(7).Value
      
      rs.MoveNext
   Loop
   Set dbgLoggingSuites.Array = xArr
   dbgLoggingSuites.ReBind
  
   If xArr.Count(1) = 0 Then
      cmdNext.Enabled = False
   End If
   
'  If MaxRow > 0 Then
'    dbgLoggingSuites.Bookmark = MakeBookmark(rs_LoggingSuite.AbsolutePosition)
'    lCurrentLoggingSuite = rs_LoggingSuite![WHAuto]
'    lCurrentLoggingRun = rs_LoggingSuite![WRAuto]
'  End If
  
'  btnReports.Enabled = MaxRow > 0
  
  
'
' set units labels on grid-column headings
'
  For i = LBound(fCols) To UBound(fCols)
    Set fld = rs.Fields(fNames(i))
    sCap = dbgLoggingSuites.Columns(fCols(i)).Caption
    dbgLoggingSuites.Columns(fCols(i)).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & g_CU.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  Next
  
  
  
  
  'xCentre Me
  
exit_sub:
  Exit Sub
  
err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub


End Sub


Private Function Getfld(icol As Integer) As String
  
  Dim i As Integer
   
  Getfld = ""
  For i = LBound(fCols) To UBound(fCols)
    If fCols(i) = icol Then
      Getfld = fNames(i)
      Exit Function
    End If
  Next
  
   
End Function

Private Function Getfmt(icol As Integer) As String
  Dim i As Integer
   
  Getfmt = ""
  For i = LBound(fCols) To UBound(fCols)
    If fCols(i) = icol Then
      Getfmt = FMT(i)
      Exit Function
    End If
  Next
  
End Function



