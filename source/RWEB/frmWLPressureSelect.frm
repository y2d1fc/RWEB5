VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmWLPressureSelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline - Select Logging Run"
   ClientHeight    =   5805
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   13575
   Icon            =   "frmWLPressureSelect.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5805
   ScaleWidth      =   13575
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSelect 
      Caption         =   "&OK"
      Height          =   375
      Left            =   12180
      TabIndex        =   3
      Top             =   210
      Width           =   1215
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   12210
      TabIndex        =   2
      Top             =   5310
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Logging Suite/Run"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5595
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11865
      Begin TrueDBGrid80.TDBGrid dbgLoggingSuites 
         Height          =   5205
         Left            =   120
         OleObjectBlob   =   "frmWLPressureSelect.frx":000C
         TabIndex        =   1
         Top             =   240
         Width           =   11595
      End
   End
End
Attribute VB_Name = "frmWLPressureSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private rs_LoggingSuite As ADODB.Recordset
Public lCurrentLoggingSuite As String
Public lCurrentLoggingRun As String
Public SuiteNo As Variant
Public RunNo As Variant
'Public dCurrentRunDate As Variant
'Public dDateMudCheck As Variant
'Public sCurrentToolString As Variant

Public ok As Boolean
Public SelectID As String

'UOM conversion
Public cu As UOM
Private stbl As String
Private fld As ADODB.field

Dim fNames() As Variant
Dim fCols() As Variant
Dim fmt() As Variant

Dim AA() As String

Dim szSelectID() As String
Dim bCanSelect As Boolean


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim Index As Long, savebm As Variant
Dim X As Variant
    
   On Error GoTo err_handler
        
   'Figure out which recordset row the bookmark refers to
   Index = IndexFromBookmark(Bookmark, 0)

   If Index < abs_Start Or Index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
      ' Cell position is invalid, so just return null to
      ' indicate failure
      GetUserData = Null
   Else
        
      On Error Resume Next
      savebm = rs_LoggingSuite.Bookmark
      On Error GoTo err_handler
      
      rs_LoggingSuite.AbsolutePosition = Index
      
      Select Case Col
         Case 0
            GetUserData = rs_LoggingSuite![Dates]
         Case 1
            GetUserData = rs_LoggingSuite![Suite]
         Case 2
            GetUserData = rs_LoggingSuite!Run_Number
         Case 3
            GetUserData = rs_LoggingSuite!Tool_String
          
         Case 4, 5
            ' UOM conversion
            Set fld = rs_LoggingSuite.Fields(Getfld(Col))
            X = cu.getX(stbl, fld.Name, fld.Value)
            GetUserData = Format(X, Getfmt(Col))
         
         Case 6
            'Selected
            If AA(Index, 2) = "True" Then
               GetUserData = True
            Else
               GetUserData = False
            End If

         Case Else
            'this should not have happened!
      End Select
   End If
    
   On Error Resume Next
   rs_LoggingSuite.Bookmark = savebm
    
exit_function:
   Exit Function
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
   Resume exit_function
  
End Function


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
         Getfmt = fmt(i)
         Exit Function
      End If
   Next
  
End Function


Private Sub btnClose_Click()
  
   Unload Me

End Sub


Private Sub btnSelect_Click()

Dim lVar As Long

   On Error GoTo err_handler
   
   SelectID = ""
    
'   lCurrentLoggingRun = rs_LoggingSuite![WRAuto]
   For lVar = 1 To UBound(AA)
      If AA(lVar, 2) = "True" Then
         If Not Len(SelectID) = 0 Then
            SelectID = SelectID & ","
         End If
         SelectID = SelectID & AA(lVar, 1)
      End If
   Next lVar
   
   ok = True
    
exit_sub:
   Unload Me
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnSelect_Click"
   Resume exit_sub
      
End Sub


Private Sub dbgLoggingSuites_DblClick()
'Stop

If dbgLoggingSuites.row <> -1 And dbgLoggingSuites.Col = 6 Then
   If dbgLoggingSuites.Splits(0).Columns(6).Style.BackColor <> &H8000000F Then
   'If dbgLoggingSuites.Splits(0).Style.BackColor <> &H8000000F Then
   ' If dbgLoggingSuites.Style.BackColor <> &H8000000F Then
   If bCanSelect Then
      AA(dbgLoggingSuites.row + 1, 2) = CBool(AA(dbgLoggingSuites.row + 1, 2) = "False")
      dbgLoggingSuites.Columns(6).Value = CBool(AA(dbgLoggingSuites.row + 1, 2))
      dbgLoggingSuites.Update
   End If
   '   End If
   ' End If
   End If
   
End If

End Sub


Private Sub dbgLoggingSuites_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid80.StyleDisp)
    rs_LoggingSuite.AbsolutePosition = Int(Bookmark)
    
    If rs_LoggingSuite.Fields("WRAuto").Value = lCurrentLoggingRun Then
        RowStyle.BackColor = &H8000000F    'Grey
    Else
        RowStyle.BackColor = &H80000005   'Window Background
    End If

End Sub


Private Sub dbgLoggingSuites_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim rpos As Long
  
   On Error GoTo err_handler
    
   rpos = IndexFromBookmark(dbgLoggingSuites.GetBookmark(0), 0)
    
   If rpos >= abs_Start Then _
      rs_LoggingSuite.AbsolutePosition = rpos

   If rpos >= abs_Start Then
      If rs_LoggingSuite.Fields("WRAuto").Value = lCurrentLoggingRun Then
         bCanSelect = False
      Else
         bCanSelect = True
      End If
   End If

'Dim bk1 As String, bk2 As String, lCurrentLoggingSuite As Long'
'
'bk1 = LastRow
'bk2 = dbgLoggingSuite.Bookmark
'If bk1 <> bk2 Then
'    Screen.MousePointer = vbHourglass
'    lCurrentLoggingSuite = dsLoggingSuite.Recordset.Fields("WHAuto").Value
'    dsLoggingRun.RecordSource = "SELECT Wireline_Run_Table.*" _
'                                & " FROM Wireline_Header_Table INNER JOIN " _
'                                & " Wireline_Run_Table ON Wireline_Header_Table.WHAuto = " _
'                                & " Wireline_Run_Table.WHAuto" _
'                                & " Where (((Wireline_Run_Table.[Well Sequence]) = " & WellID & ")" _
'                                & " And ((Wireline_Run_Table.WHAuto) = " & lCurrentLoggingSuite & "))" _
'                                & " ORDER BY Wireline_Run_Table.[Sequence], Wireline_Run_Table.Run_Number"
'    dsLoggingRun.Refresh
'    If dsLoggingRun.Recordset.RecordCount = 0 Then
'        btnPressures.Enabled = False
'    Else
'        btnPressures.Enabled = True
'    End If
'    Screen.MousePointer = vbDefault
'End If

exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingSuites_RowColChange"
   Resume exit_sub
  
End Sub


Private Sub dbgLoggingSuites_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
Dim ColIndex As Integer, j As Integer
Dim RowsFetched As Integer, i As Long
Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler

    RowsFetched = 0
    
    For i = 0 To RowBuf.RowCount - 1
      ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, _
                   OffSet + i)
    
      ' If the next row is BOF or EOF, then stop fetching
      ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
      ' Place the record data into the row buffer

        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.Value(i, j) = GetUserData(Bookmark, _
                                 ColIndex)
        Next j
    
      ' Set the bookmark for the row
        RowBuf.Bookmark(i) = Bookmark
    
      ' Increment the count of fetched rows
        RowsFetched = RowsFetched + 1
    Next i
    
'   Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
'   Set the approximate scroll bar position. Only
'   nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
              ApproximatePosition = NewPosition
   dbgLoggingSuites.ApproxCount = MaxRow

exit_sub:
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingSuites_UnboundReadDataEx"
   Resume exit_sub
  
End Sub


Private Sub Form_Activate()
   HandleEmptyGrid
End Sub


Private Sub HandleEmptyGrid()
Dim sMsg As String
   
   On Error GoTo err_handler
   
   If (rs_LoggingSuite.RecordCount = 0) And (frmWLPressureHeader.Visible) Then
            
      sMsg = "There are no Logging Suites with Runs." & vbCr _
         & vbCr & "General steps to create a logging run:-" _
         & vbCr & "1.  Go to the Logging screen" _
         & vbCr & "2.  Add a logging suite" _
         & vbCr & "3.  Define a mud record for new suite" _
         & vbCr & "4.  Add a logging run."

      If (MsgBox(sMsg, vbOKOnly + vbInformation, "No Logging Suites with Runs") = vbOK) Then
         Unload Me
      End If
   End If

exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
   Resume exit_sub
  
End Sub


Private Sub Form_Load()
Dim sSQL As String, Criteria As String
Dim sCap As String
Dim i As Integer
Dim nSelect As Long
Dim lVar As Long

   On Error GoTo err_handler
  
   Screen.MousePointer = vbHourglass
   
   ok = False
   
   dbgLoggingSuites.FetchRowStyle = True
   
   'Set units conversion object
   Set cu = New UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load cu.ConnectionString, Cur_DisplayUnit
   stbl = "Wireline_Run_Table"

   'UOM Conversion arrays:-
   fNames = Array("Log_From_Depth", "Log_To_Depth")
   
   fCols = Array(4, 5)                   '..grid column fields
   fmt = Array("0.00", "0.00")           '..format decimals


  
  'frmSWCMain.Caption = sAppName & "  -  " & sWellName
  
   sSQL = "SELECT Wireline_Header_Table.Dates, Wireline_Header_Table.Suite, " _
      & "   Wireline_Run_Table.Run_Number, Wireline_Run_Table.Tool_String, " _
      & "   Wireline_Run_Table.Log_From_Depth , Wireline_Run_Table.Log_To_Depth, " _
      & "   Wireline_Header_Table.WHAuto, Wireline_Run_Table.WRAuto " _
      & " FROM ((Wireline_Header_Table INNER JOIN Wireline_Run_Table ON " _
      & "   Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto) "
   sSQL = sSQL & "  INNER JOIN Wireline_Pressure_Data_Table ON Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto)"
   sSQL = sSQL & " WHERE Wireline_Header_Table.HoleID = " & SqlChar(HoleId)
   sSQL = sSQL & " AND Wireline_Header_Table.WHAuto = " & SqlChar(lCurrentLoggingSuite)
   sSQL = sSQL & " GROUP BY Wireline_Header_Table.Dates,Wireline_Header_Table.Suite, Wireline_Run_Table.Seq, Wireline_Run_Table.Run_Number,Wireline_Run_Table.Tool_String,Wireline_Run_Table.Log_From_Depth , Wireline_Run_Table.Log_To_Depth,Wireline_Header_Table.WHAuto, Wireline_Run_Table.WRAuto"
   sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite, Wireline_Run_Table.Seq, Wireline_Run_Table.Run_Number"


  Set rs_LoggingSuite = New ADODB.Recordset
  rs_LoggingSuite.CursorLocation = adUseClient
  RWEB_Open
  rs_LoggingSuite.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_LoggingSuite.ActiveConnection = Nothing
  RWEB_Close
  
  
   szSelectID = Split(SelectID, ",")

   'Setup grid
   MaxRow = rs_LoggingSuite.RecordCount
   MaxCol = 7
   dbgLoggingSuites.Columns(0).Merge = True
   dbgLoggingSuites.Columns(1).Merge = True
   dbgLoggingSuites.Rebind
   If MaxRow > 0 Then
'      dbgLoggingSuites.Bookmark = MakeBookmark(rs_LoggingSuite.AbsolutePosition)
'      lCurrentLoggingSuite = rs_LoggingSuite![WHAuto]
'      lCurrentLoggingRun = rs_LoggingSuite![WRAuto]
      ReDim AA(MaxRow, 2)
      nSelect = 1
      Do While Not rs_LoggingSuite.EOF
         On Error Resume Next
         lVar = UBound(szSelectID)
         On Error GoTo err_handler
         
         'If lVar > 0 Then
               AA(nSelect, 1) = rs_LoggingSuite.Fields("WRAuto").Value
            For lVar = LBound(szSelectID) To UBound(szSelectID)
               If rs_LoggingSuite.Fields("WRAuto").Value = szSelectID(lVar) Then
                  AA(nSelect, 2) = True
                  Exit For
               Else
                  AA(nSelect, 2) = False
               End If
            Next
         'End If
         nSelect = nSelect + 1
         rs_LoggingSuite.MoveNext
      Loop
   Else
      ReDim AA(0)
   End If
  
   btnSelect.Enabled = MaxRow > 0
  
  
   '
   'Set units labels on grid-column headings
   '
   For i = LBound(fCols) To UBound(fCols)
      Set fld = rs_LoggingSuite.Fields(fNames(i))
      sCap = dbgLoggingSuites.Columns(fCols(i)).Caption
      dbgLoggingSuites.Columns(fCols(i)).Caption = Mid(sCap, 1, InStr(sCap, _
         "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
   Next
  
exit_sub:
   Screen.MousePointer = vbDefault
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
   Resume Next 'exit_sub
  
End Sub


Private Sub Form_Unload(Cancel As Integer)
   On Error Resume Next
   If Not rs_LoggingSuite Is Nothing Then
      rs_LoggingSuite.Close
      Set rs_LoggingSuite = Nothing
   End If
End Sub


