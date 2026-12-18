VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmAddUnit 
   Caption         =   "Add Unit"
   ClientHeight    =   4050
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7860
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmAddUnit.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4050
   ScaleWidth      =   7860
   StartUpPosition =   2  'CenterScreen
   Begin TrueOleDBGrid60.TDBDropDown tdbdPosc 
      Height          =   2265
      Left            =   630
      OleObjectBlob   =   "frmAddUnit.frx":0442
      TabIndex        =   5
      Top             =   1080
      Width           =   6765
   End
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   390
      Left            =   0
      ScaleHeight     =   330
      ScaleWidth      =   7800
      TabIndex        =   0
      Top             =   0
      Width           =   7860
      Begin VB.CheckBox chkShowType 
         Caption         =   "Show Category"
         Height          =   252
         Left            =   2460
         TabIndex        =   7
         Top             =   46
         Visible         =   0   'False
         Width           =   1692
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   345
         Left            =   0
         TabIndex        =   6
         Top             =   0
         Width           =   612
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "Close"
         Height          =   345
         Left            =   7200
         TabIndex        =   3
         Top             =   0
         Width           =   612
      End
      Begin VB.CommandButton cmdHelp 
         Height          =   345
         Left            =   6480
         Picture         =   "frmAddUnit.frx":4253
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   390
      End
      Begin VB.CommandButton cmdPreview 
         Height          =   345
         Left            =   6060
         Picture         =   "frmAddUnit.frx":4355
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   390
      End
   End
   Begin TrueOleDBGrid60.TDBGrid tdbgUnits 
      Align           =   1  'Align Top
      Height          =   3615
      Left            =   0
      OleObjectBlob   =   "frmAddUnit.frx":4887
      TabIndex        =   4
      Top             =   390
      Width           =   7860
   End
End
Attribute VB_Name = "frmAddUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const abs_start = 1

Dim rs_Units As ADODB.Recordset
Dim rs_Clone As ADODB.Recordset
Dim rs As ADODB.Recordset
Dim rs_Data As ADODB.Recordset
Dim m_Lu_ID As Long
Dim MaxRow As Long
Dim MaxCol As Integer
Dim DataChanged As Boolean
Dim cnn As ADODB.Connection



Private Function GetRelativeBookmark(Bookmark As Variant, _
        offset As Long) As Variant
' GetRelativeBookmark is used to get a bookmark for a
' row that is a specified number of rows away from the
' given row. Offset specifies the number of rows to
' move. A positive Offset indicates that the desired
' row is after the one referred to by Bookmark, and a
' negative Offset means it is before the one referred
' to by Bookmark.
    
    Dim Index As Long
    
' Compute the row index for the desired row
    Index = IndexFromBookmark(Bookmark, offset)

    If Index < abs_start Or Index >= MaxRow + abs_start Then
        ' Index refers to a row before the first or after
        ' the last, so just return Null.
        GetRelativeBookmark = Null
    Else
        GetRelativeBookmark = MakeBookmark(Index)
    End If
End Function
Private Function IndexFromBookmark(Bookmark As Variant, _
        offset As Long) As Long
' This support function is used only by the remaining
' (tdbg) support functions. It is not used directly by the
' unbound events.

' IndexFromBookmark computes the row index that
' corresponds to a row that is (Offset) rows from the
' row specified by the Bookmark parameter. For example,
' if Bookmark refers to the index 50 of the dataset
' array and Offset = -10, then IndexFromBookmark will
' return 50 + (-10), or 40. Thus to get the index of

' the row specified by the bookmark itself, call
' IndexFromBookmark with an Offset of 0. If the given
' Bookmark is Null, it refers to BOF or EOF. If
' Offset < 0, the grid is requesting rows before the
' row specified by Bookmark, and so we must be at EOF
' because prior rows do not exist for BOF. Conversely,
' if Offset > 0, we are at BOF.
    
    Dim Index As Long
    
    If IsNull(Bookmark) Then
        If offset < 0 Then
            ' Bookmark refers to EOF. Since (MaxRow - 1)
            ' is the index of the last record, we can use
            ' an index of (MaxRow) to represent EOF.
            Index = MaxRow + offset + abs_start
        Else
            ' Bookmark refers to BOF. Since 0 is the index
            ' of the first record, we can use an index of
            ' -1 to represent BOF.
            Index = -1 + offset + abs_start
        End If
    Else
        ' Convert string to long integer
        Index = Val(Bookmark) + offset
    End If
    

' Check to see if the row index is valid:
'   (0 <= Index < MaxRow).
' If not, set it to a large negative number to
' indicate that it is invalid.
    If Index >= abs_start And Index < MaxRow + abs_start Then
       IndexFromBookmark = Index
    Else
       IndexFromBookmark = -9999
    End If
End Function
Private Function getuserdata(Bookmark As Variant, Col As Integer) As Variant
Dim Index As Long
    
    On Error GoTo err_handler
        
    'Figure out which recordset row the bookmark refers to
    'Index = IndexFromBookmark(Bookmark, abs_Start)
    Index = IndexFromBookmark(Bookmark, 0)
    
    If Index < abs_start Or Index >= MaxRow + abs_start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        getuserdata = Null
    Else
                
        rs_Units.AbsolutePosition = Index
     
        Select Case Col
            Case 0: getuserdata = rs_Units![SI_Flag]
            Case 1: getuserdata = rs_Units![Unit_Cat_Id]
            Case 2: getuserdata = rs_Units![Unit_Name]
            Case 3: getuserdata = rs_Units![Unit_LongName]
            Case 4: getuserdata = rs_Units![Unit_Id]
            Case Else
                'this should not have happened!
        End Select
       
        
    End If
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".getuserdata"
    Resume Next 'exit_function

End Function

Private Function NextId() As Long
  NextId = m_Lu_ID
  m_Lu_ID = m_Lu_ID + 1
End Function
Private Function StoreUserData(Bookmark As Variant, Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

Dim Index As Long
    
    On Error GoTo err_handler
    
    'Figure out which row the bookmark refers to
    Index = IndexFromBookmark(Bookmark, 0)
    
    If Index < abs_start Or Index >= MaxRow + abs_start Or Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null
        ' to indicate failure
        StoreUserData = False
    Else
       
       rs_Units.AbsolutePosition = Index
       
       Select Case Col
            Case 0: rs_Units![SI_Flag] = Userval
            Case 1: rs_Units![Unit_Cat_Id] = Userval
            Case 2: rs_Units![Unit_Name] = Userval
            Case 3: rs_Units![Unit_LongName] = Userval
            Case 4: rs_Units![Unit_Id] = Userval
            Case Else
            ' this should not have happened!
        End Select
        
        StoreUserData = True
       
    End If
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".StoreUserData"
    Resume Next 'exit_function
    
End Function

Private Sub chkShowType_Click()
  Select Case chkShowType.Value
    Case 0
      tdbgUnits.Columns(1).Visible = False
    Case 1
      tdbgUnits.Columns(1).Visible = True
  End Select
  
End Sub




Private Sub cmdClose_Click()
 
  
  On Error GoTo err_handler
  If tdbgUnits.DataChanged Then tdbgUnits.Update
  If DataChanged Then
    cnn.Open
    Set rs_Units.ActiveConnection = cnn
    rs_Units.UpdateBatch
    Set rs_Units.ActiveConnection = Nothing
    cnn.Close
  End If
  
  Unload Me
  
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdClose_Click"
    Resume exit_sub
  
End Sub



Private Sub cmdDelete_Click()
    
    Dim iresp As Integer
    
    iresp = MsgBox("Are you sure?", vbQuestion + vbYesNo, "Confirm Delete?")
    If iresp = vbYes Then
      MaxRow = MaxRow - 1
      rs_Units.Delete
      Set rs_Clone = rs_Units.Clone
      DataChanged = True
      tdbgUnits.ApproxCount = MaxRow
      tdbgUnits.ReBind
      If MaxRow > 0 Then
        rs_Units.MoveFirst
        tdbgUnits.MoveFirst
      End If
    End If
  
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume exit_sub
        
End Sub

Private Sub cmdPreview_Click()
  tdbgUnits.PrintInfo.PrintPreview
End Sub

Private Sub Form_Load()
 
  Dim ssql As String
  Dim rs As ADODB.Recordset
  Dim rs_temp As ADODB.Recordset
  
  Dim cItem As TrueOleDBGrid60.ValueItem
  
  On Error GoTo err_handler
  Screen.MousePointer = vbHourglass
  
' retrieve grid recordset
  ssql = "SELECT LU_Id, Unit_Id, Unit_Cat_Id, Unit_Name, " _
    & "Unit_LongName, SI_Flag From LU_Units " _
    & "Where Unit_Cat_Id =" & frmSetCategoryUnits.cur_cat_id _
    & " ORDER BY Unit_Name"
    
  Set cnn = frmSetCategoryUnits.cnn
  Set rs_Units = New ADODB.Recordset
  rs_Units.CursorLocation = adUseClient
  cnn.Open
  rs_Units.Open ssql, cnn, adOpenStatic, adLockBatchOptimistic, adCmdText
  Set rs_Units.ActiveConnection = Nothing
  cnn.Close
  
  Set rs_Clone = New ADODB.Recordset
  Set rs_Clone = rs_Units.Clone
  
  MaxRow = rs_Units.RecordCount
  MaxCol = 5
  tdbgUnits.ReBind
  
  
  
' define a new record primary key
  If rs_Clone.RecordCount > 0 Then
    ssql = "SELECT MAX(LU_Id) AS MaxOfLU_Id From LU_Units"
    Set rs_temp = New ADODB.Recordset
    rs_temp.CursorLocation = adUseClient
    cnn.Open
    rs_temp.Open ssql, cnn, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs_temp.ActiveConnection = Nothing
    cnn.Close
    If rs_temp.RecordCount > 0 Then
      m_Lu_ID = IIf(IsNull(rs_temp!MaxOfLU_Id), 1, rs_temp!MaxOfLU_Id + 1)
    Else
      m_Lu_ID = 1
    End If
    rs_temp.Close
    Set rs_temp = Nothing
  Else
    m_Lu_ID = 1
  End If
  
    
' set grid dropdowns:-

' Unit categories
  ssql = "SELECT Unit_Cat_Id, Unit_Cat_Name " _
    & "From LU_Unit_Categories ORDER BY Unit_Cat_Id, Unit_Cat_Name "
  Set rs = New ADODB.Recordset
  rs.CursorLocation = adUseClient
  cnn.Open
  rs.Open ssql, cnn, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs.ActiveConnection = Nothing
  cnn.Close
  
  tdbgUnits.Columns(1).ValueItems.Clear
  tdbgUnits.Columns(1).ValueItems.Translate = True
  tdbgUnits.Columns(1).ValueItems.Presentation = dbgComboBox
  Set cItem = New TrueOleDBGrid60.ValueItem
  Do While Not rs.EOF
    cItem.DisplayValue = rs![Unit_Cat_Name]
    cItem.Value = rs![Unit_Cat_Id]
    tdbgUnits.Columns(1).ValueItems.Add cItem
    rs.MoveNext
  Loop
  
  tdbgUnits.Caption = frmSetCategoryUnits.cur_cat_Name
  chkShowType.Visible = False 'frmSetCategoryUnits.bProgrammer
  
' Sql to pull out list of SI units -
  ssql = "SELECT distinct Posc_Conv.[ref_si_unit_of_measure] " _
    & "From Posc_Conv Order by [ref_si_unit_of_measure]"
    
  rs.Close
  cnn.Open
  rs.Open ssql, cnn, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs.ActiveConnection = Nothing
  cnn.Close
  
  tdbgUnits.Columns(2).ValueItems.Clear
  tdbgUnits.Columns(2).ValueItems.Translate = True
  Set cItem = New TrueOleDBGrid60.ValueItem
  Do While Not rs.EOF
    cItem.DisplayValue = rs![ref_si_unit_of_measure]
    cItem.Value = rs![ref_si_unit_of_measure]
    tdbgUnits.Columns(2).ValueItems.Add cItem
    rs.MoveNext
  Loop
  
  
' Sql to populate POSC reference dropdown  -
  ssql = "SELECT ref_customary_unit_of_measure, ref_si_unit_of_measure, " _
    & "factor_a, factor_b, factor_c, factor_d, Unit_Id " _
    & "From Posc_Conv ORDER BY ref_customary_unit_of_measure"
    
  rs.Close
  cnn.Open
  rs.Open ssql, cnn, adOpenStatic, adLockReadOnly, adCmdText
  Set rs.ActiveConnection = Nothing
  cnn.Close
  
  tdbgUnits.Columns(4).ValueItems.Clear
  tdbgUnits.Columns(4).ValueItems.Translate = True
  Set cItem = New TrueOleDBGrid60.ValueItem
  cItem.DisplayValue = ""
  cItem.Value = 0
  tdbgUnits.Columns(4).ValueItems.Add cItem
  Do While Not rs.EOF
    cItem.DisplayValue = rs![ref_customary_unit_of_measure]
    cItem.Value = rs![Unit_Id]
    tdbgUnits.Columns(4).ValueItems.Add cItem
    rs.MoveNext
  Loop
  
  tdbdPosc.DataSource = rs
  
' existing numeric field data that have been assigned units
  ssql = "SELECT TableName, FieldName, InternalUnits_Id, " _
    & "MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, " _
    & "Unit_Cat_Id From tbl_Unit_Conversions Where   " _
    & "(NOT (InternalUnits_Id IS NULL)) " _
    & "AND (NOT (MetricUnits_Id IS NULL)) AND (NOT (ImperialUnits_Id IS NULL)) " _
    & "AND (NOT (API_Units_Id IS NULL)) AND (NOT (CustomUnits_Id IS NULL)) AND " _
    & "(NOT (Unit_Cat_Id IS NULL))"
    
  Set rs_Data = New ADODB.Recordset
  rs_Data.CursorLocation = adUseClient
  cnn.Open
  rs_Data.Open ssql, cnn, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_Data.ActiveConnection = Nothing
  cnn.Close
  
  Screen.MousePointer = vbNormal
  
   
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume Next 'exit_sub

End Sub



Private Sub Form_Resize()
  If WindowState <> vbMinimized Then
    cmdClose.Move Me.ScaleWidth - cmdClose.Width - 50, 0, cmdClose.Width, cmdClose.Height
    cmdHelp.Move Me.ScaleWidth - cmdHelp.Width _
    - cmdClose.Width - 50, _
    0, cmdHelp.Width, cmdHelp.Height
    cmdPreview.Move Me.ScaleWidth - cmdHelp.Width - cmdPreview.Width - cmdClose.Width - 50, _
      0, cmdPreview.Height
    tdbgUnits.Move 0, Picture1.Height, _
      Me.ScaleWidth, Me.ScaleHeight - Picture1.Height
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
 On Error Resume Next
 rs.Close
 Set rs = Nothing
 rs_Units.Close
 Set rs_Units = Nothing
 rs_Clone.Close
 Set rs_Clone = Nothing
 

End Sub



Private Sub tdbgUnits_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
   If ColIndex = 1 Then
     If Len(tdbgUnits.Columns(1)) = 0 Then
       MsgBox "Category field must be completed."
       Cancel = False
      End If
   ElseIf ColIndex = 2 Then
     If Len(tdbgUnits.Columns(2)) = 0 Then
       MsgBox "This field must be completed."
       Cancel = False
     Else
       If Len(tdbgUnits.Columns(1)) = 0 Then Exit Sub
       With frmAddUnit
         rs_Clone.Filter = "[Unit_Cat_Id]=" & tdbgUnits.Columns(1).Value _
           & " AND [Unit_Name]='" & Trim(tdbgUnits.Columns(2)) & " '"
         If Not rs_Clone.EOF Then
           MsgBox "This name already exists in category.", vbOKOnly
           Cancel = True
         End If
       End With
     End If
   End If
End Sub



Private Sub tdbgUnits_Error(ByVal DataError As Integer, Response As Integer)
    Dim lError As Long
    
    If DataError = 16389 Then
        Response = 0  'data error generated by cancel delete
    Else
        lError = DataError
        LogError lError, tdbgUnits.ErrorText, Me.Name & ".tdbgUnits_Error (TrueDBGrid)"
        Response = 0
    End If
    
End Sub



Private Sub tdbgUnits_LostFocus()
  If tdbgUnits.DataChanged Then tdbgUnits.Update
End Sub

Private Sub TDBGUnits_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  
  If Not IsNull(tdbgUnits.Bookmark) Then
    rs_Units.AbsolutePosition = tdbgUnits.Bookmark
  Else
    Exit Sub
  End If
  
  If tdbgUnits.AddNewMode = dbgNoAddNew Then
    If Len(tdbgUnits.Columns(0)) = 0 Or IsNull(tdbgUnits.Columns(0)) _
      Or tdbgUnits.Columns(0) = "0" _
    Then
      tdbgUnits.Columns(0) = "0"
      tdbgUnits.Columns(2).ValueItems.Translate = False
      tdbgUnits.Columns(2).ValueItems.Presentation = dbgNormal
      tdbgUnits.Columns(4).Locked = False
    Else
      tdbgUnits.Columns(2).ValueItems.Translate = True
      tdbgUnits.Columns(2).ValueItems.Presentation = dbgComboBox
      tdbgUnits.Columns(4).Locked = True
      rs_Units![Unit_Id] = 0
    End If
   
    rs_Data.Filter = "InternalUnits_Id = " & rs_Units!Unit_Id _
    & " OR MetricUnits_Id = " & rs_Units!Unit_Id _
    & " OR ImperialUnits_Id = " & rs_Units!Unit_Id _
    & " OR API_Units_Id = " & rs_Units!Unit_Id _
    & " OR CustomUnits_Id = " & rs_Units!Unit_Id
   
    cmdDelete.Enabled = rs_Data.RecordCount = 0
 Else
    If Len(tdbgUnits.Columns(0)) = 0 Or IsNull(tdbgUnits.Columns(0)) _
      Or tdbgUnits.Columns(0) = "0" _
    Then
      tdbgUnits.Columns(2).ValueItems.Translate = True
      tdbgUnits.Columns(2).ValueItems.Presentation = dbgComboBox
      tdbgUnits.Columns(4).Locked = True
    Else
      tdbgUnits.Columns(2).ValueItems.Translate = False
      tdbgUnits.Columns(2).ValueItems.Presentation = dbgNormal
      tdbgUnits.Columns(4).Locked = False
    End If
    cmdDelete.Enabled = False
 End If
 
End Sub

Private Sub TDBGUnits_SelChange(Cancel As Integer)
  tdbgUnits.SetFocus
End Sub

Private Sub tdbgUnits_UnboundAddData(ByVal RowBuf As TrueOleDBGrid60.RowBuffer, NewRowBookmark As Variant)
    Dim i As Integer, non_null As Integer, icount As Integer
    Dim NewVal As Variant
    
    On Error GoTo err_handler
    
'   Create a new row in the array and get a bookmark for
'   the new row
    NewRowBookmark = GetNewBookmark()

   

   'Loop over all the columns of the row, storing non-Null values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        'Note that since only one row of data may be
        'added at a time, the first index of the row
        'buffer Value array is always 0.
        NewVal = RowBuf.Value(0, i)
        If IsNull(NewVal) Then
            'The row buffer does not contain a value for
            'this column.  A default value should be set.
            'A convenient value is the default value for
            'the column.
            NewVal = tdbgUnits.Columns(i).DefaultValue
        Else
            'Now store the new values.
            If Not StoreUserData(NewRowBookmark, i, NewVal) Then
                'Storage of the data has failed.  Delete the
                'added row using a function, DeleteRow, which
                'takes a bookmark as an argument.  Also,
                'indicate that the update has failed by setting
                'RowCount to 0.
                DeleteRow NewRowBookmark
                RowBuf.RowCount = 0
                Exit Sub             'It failed, so exit the event.
            Else
                icount = icount + 1  'count successful column changes
            End If
        End If
    Next i
  
    If icount > 0 Then
        rs_Units.Update
        DataChanged = True
    End If
   
   
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgUnits_UnboundAddData"
    Resume exit_sub
End Sub

Private Function DeleteRow(Bookmark As Variant) As Boolean
'DeleteRow is called to logically delete a record
'(row) from the array.  The row to be deleted is
'given by the Bookmark parameter.

    Dim i As Long, Index As Long
    Dim j As Integer

    On Error GoTo err_handler

    'Figure out which row index the bookmark refers to
    Index = IndexFromBookmark(Bookmark, 0)
      
    If Index < abs_start Or Index >= MaxRow + abs_start Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow = False
        Exit Function
    End If
    
    'Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
      
    rs_Units.AbsolutePosition = Index
    
    rs_Units.Delete
    
    DeleteRow = True
    DataChanged = True
    
  
    'Calibrate scroll bars based on new dataset size
    tdbgUnits.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DeleteRow"
    Resume exit_function

End Function
Private Function GetNewBookmark() As Variant

'GetNewBookmark is called when we need to create a
'bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler

    'Since the grid row index of the last record is
    '(MaxRow), the next available index for the row
    'to be added is (MaxRow+1), so create a bookmark for
    'the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_start)
    
    'Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
  
    'Add a new row to the dataset
    
    rs_Units.AddNew
    rs_Units![LU_Id] = NextId
    rs_Units![Unit_Id] = 0
    rs_Units![SI_Flag] = 0
    rs_Units![Unit_Cat_Id] = frmSetCategoryUnits.cur_cat_id
  
    'Calibrate the scroll bars based on the new dataset
    'size.
    tdbgUnits.ApproxCount = MaxRow
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"
    
    Resume Next 'exit_function

End Function

Private Sub tdbgUnits_UnboundReadDataEx(ByVal RowBuf As TrueOleDBGrid60.RowBuffer, StartLocation As Variant, ByVal offset As Long, ApproximatePosition As Long)
    
    Dim ColIndex As Integer, j As Integer
    Dim RowsFetched As Integer, i As Long
    Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler
    
    RowsFetched = 0
      
    For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, offset + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        ' Place the record data into the row buffer
        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.Value(i, j) = getuserdata(Bookmark, ColIndex)
        Next j
    
        ' Set the bookmark for the row
        RowBuf.Bookmark(i) = Bookmark
    
        ' Increment the count of fetched rows
        RowsFetched = RowsFetched + 1
    Next i
    
    ' Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
    ' Set the approximate scroll bar position. Only
    ' nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, offset)
    If NewPosition >= 0 Then _
        ApproximatePosition = NewPosition
    tdbgUnits.ApproxCount = MaxRow
     
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgUnits_UnboundReadDataEx"
    Resume exit_sub
  
End Sub

Private Sub tdbgUnits_UnboundWriteData(ByVal RowBuf As TrueOleDBGrid60.RowBuffer, WriteLocation As Variant)
    Dim i As Integer, icount As Integer
  
    On Error GoTo err_handler
    
    'Loop over all the columns of the row, storing
    'all values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.Value(0, i)) Then
            If Not StoreUserData(WriteLocation, i, RowBuf.Value(0, i)) Then
                RowBuf.RowCount = 0 ' Tell the grid the
                                    ' update failed, so
            Else                    ' exit the event.
               icount = icount + 1
            End If
        End If
    Next i
    
    If icount > 0 Then
        rs_Units.Update
        DataChanged = True
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgUnits_UnboundWriteData"
    Resume exit_sub
  
End Sub

Private Sub tdbgUnits_Validate(Cancel As Boolean)
  If Len(Trim(tdbgUnits.Columns(0))) = 0 And _
      Len(Trim(tdbgUnits.Columns(1))) = 0 And _
      Len(Trim(tdbgUnits.Columns(2))) = 0 And _
      Len(Trim(tdbgUnits.Columns(4))) = 0 _
   Then
     Exit Sub
   End If
   
   If tdbgUnits.Columns(1).Visible And _
      Len(tdbgUnits.Columns(1)) = 0 _
   Then
      MsgBox "Category must be completed."
      Cancel = True
   ElseIf Len(tdbgUnits.Columns(2)) = 0 Then
      MsgBox "Unit Name must be completed."
      Cancel = True
   ElseIf Len(tdbgUnits.Columns(0)) = 0 And Len(tdbgUnits.Columns(4)) = 0 Then
      MsgBox "Reference Name must be completed."
      Cancel = True
   End If
End Sub
