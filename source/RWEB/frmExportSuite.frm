VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmExportSuite 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   5610
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8490
   Icon            =   "frmExportSuite.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   8490
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command2 
      Caption         =   "Cancel"
      Height          =   435
      Left            =   6930
      TabIndex        =   1
      Top             =   5010
      Width           =   1245
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Next >>"
      Height          =   435
      Left            =   5520
      TabIndex        =   0
      Top             =   5010
      Width           =   1245
   End
   Begin TrueDBGrid80.TDBGrid dbgLoggingSuites 
      Height          =   3255
      Left            =   120
      OleObjectBlob   =   "frmExportSuite.frx":000C
      TabIndex        =   2
      Top             =   300
      Width           =   8055
   End
End
Attribute VB_Name = "frmExportSuite"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public AllOK As Boolean
Public LoggingRunID As String

Private CU As Geol_UOM.UOM

Private stbl As String
Private fld As ADODB.field

Dim fNames() As Variant
Dim fCols() As Variant
Dim FMT() As Variant

Dim xArr As XArrayDBObject.XArrayDB

Private Sub Command1_Click()
   LoggingRunID = dbgLoggingSuites.Columns(7).Value
   AllOK = True
   Unload Me
End Sub

Private Sub Command2_Click()
   AllOK = False
   Unload Me
End Sub


Private Sub Form_Load()
Dim sSQL As String, Criteria As String
Dim sCap As String
Dim i As Integer
Dim rs As ADODB.Recordset
Dim X

  On Error GoTo err_handler
   
   AllOK = False
  
' set units conversion object
  Set CU = New Geol_UOM.UOM
  CU.Load
  stbl = "Wireline_Run_Table"


' UOM Conversion arrays:-
  fNames = Array("Log_From_Depth", "Log_To_Depth")
  
  fCols = Array(4, 5)                   '..grid column fields
  FMT = Array("0.00", "0.00")           '..format decimals


  
  'frmSWCMain.Caption = sAppName & "  -  " & sWellName
  
   sSQL = "SELECT Wireline_Header_Table.Dates, Wireline_Header_Table.Suite, " _
      & " Wireline_Run_Table.Run_Number, Wireline_Run_Table.Tool_String, " _
      & " Wireline_Run_Table.Log_From_Depth , Wireline_Run_Table.Log_To_Depth, " _
      & " Wireline_Header_Table.WHAuto, Wireline_Run_Table.WRAuto " _
      & " FROM Wireline_Header_Table INNER JOIN Wireline_Run_Table ON " _
      & "   Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto " _
      & " WHERE (Wireline_Header_Table.HoleID = " & SqlChar(HoleId) & ")"
   sSQL = sSQL & " AND ((SELECT COUNT(Pretest_Number) FROM Wireline_Pressure_Data_Table "
   sSQL = sSQL & "      WHERE Wireline_Pressure_Data_Table.WRAuto = Wireline_Run_Table.WRAuto) > 0)"
   sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite, Wireline_Run_Table.Run_Number"
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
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
      
      xArr.Value(xArr.UpperBound(1), 0) = rs.Fields(0).Value
      xArr.Value(xArr.UpperBound(1), 1) = rs.Fields(1).Value
      xArr.Value(xArr.UpperBound(1), 2) = rs.Fields(2).Value
      xArr.Value(xArr.UpperBound(1), 3) = rs.Fields(3).Value
            
      Set fld = rs.Fields(Getfld(4))
      X = CU.getX(stbl, fld.Name, fld.Value)
      xArr.Value(xArr.UpperBound(1), 4) = Format(X, Getfmt(4))
      
      Set fld = rs.Fields(Getfld(5))
      X = CU.getX(stbl, fld.Name, fld.Value)
      xArr.Value(xArr.UpperBound(1), 5) = Format(X, Getfmt(5))
      
      xArr.Value(xArr.UpperBound(1), 6) = rs.Fields(6).Value
      xArr.Value(xArr.UpperBound(1), 7) = rs.Fields(7).Value
      
      rs.MoveNext
   Loop
   Set dbgLoggingSuites.Array = xArr
   dbgLoggingSuites.Rebind
  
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
      "(x")) & CU.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  Next
  
  
  
  
  'xCentre Me
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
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

