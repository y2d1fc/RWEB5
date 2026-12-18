VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmAddPosc 
   Caption         =   "POSC Reference Units"
   ClientHeight    =   4980
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7875
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmAddPosc.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4980
   ScaleWidth      =   7875
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   390
      Left            =   0
      ScaleHeight     =   330
      ScaleWidth      =   7815
      TabIndex        =   1
      Top             =   0
      Width           =   7875
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   345
         Left            =   3090
         TabIndex        =   5
         Top             =   0
         Width           =   612
      End
      Begin VB.CommandButton cmdPreview 
         Height          =   345
         Left            =   1320
         Picture         =   "frmAddPosc.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   390
      End
      Begin VB.CommandButton cmdHelp 
         Height          =   345
         Left            =   720
         Picture         =   "frmAddPosc.frx":0974
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   390
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "Close"
         Height          =   345
         Left            =   6330
         TabIndex        =   2
         Top             =   0
         Width           =   612
      End
   End
   Begin TrueOleDBGrid60.TDBGrid tdbgPOSC 
      Align           =   1  'Align Top
      Height          =   4635
      Left            =   0
      OleObjectBlob   =   "frmAddPosc.frx":0A76
      TabIndex        =   0
      Top             =   390
      Width           =   7875
   End
End
Attribute VB_Name = "frmAddPosc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rs_Posc As ADODB.Recordset
Dim rs_UnitsFilter As ADODB.Recordset
Dim rs_PoscClone As ADODB.Recordset
Dim cn As ADODB.Connection
Dim MaxRow As Long
Dim MaxCol As Integer
Dim abs_start As Long
Dim m_Unit_ID As Long
Dim DataChanged As Boolean

Private Function NextId() As Long
  NextId = m_Unit_ID
  m_Unit_ID = m_Unit_ID + 1
End Function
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
      
    rs_Posc.AbsolutePosition = Index
    
    rs_Posc.Delete
    
    DeleteRow = True
    DataChanged = True
    
  
    'Calibrate scroll bars based on new dataset size
    tdbgPOSC.ApproxCount = MaxRow
    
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
    
    rs_Posc.AddNew
    rs_Posc![Unit_Id] = NextId()
    
  
    'Calibrate the scroll bars based on the new dataset
    'size.
    tdbgPOSC.ApproxCount = MaxRow
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"
    
    Resume Next 'exit_function

End Function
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
                
        rs_Posc.AbsolutePosition = Index
    
        Select Case Col
        
        Case 0: getuserdata = rs_Posc![ref_customary_unit_of_measure]
            Case 1: getuserdata = rs_Posc![ref_si_unit_of_measure]
            Case 2: getuserdata = rs_Posc![Factor_a]
            Case 3: getuserdata = rs_Posc![Factor_b]
            Case 4: getuserdata = rs_Posc![Factor_c]
            Case 5: getuserdata = rs_Posc![Factor_d]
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
       
       rs_Posc.AbsolutePosition = Index
       
       Select Case Col
            Case 0: rs_Posc![ref_customary_unit_of_measure] = Userval
            Case 1: rs_Posc![ref_si_unit_of_measure] = Userval
            Case 2: rs_Posc![Factor_a] = Userval
            Case 3: rs_Posc![Factor_b] = Userval
            Case 4: rs_Posc![Factor_c] = Userval
            Case 5: rs_Posc![Factor_d] = Userval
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
Public Sub RefetchData()
  
  
  Dim ssql As String
  
  Set rs_Posc = Nothing
  DataChanged = False
  
  ssql = "SELECT Posc_Conv.[ref_customary_unit_of_measure], " _
    & "Posc_Conv.[ref_si_unit_of_measure], Posc_Conv.[factor_a], " _
    & "Posc_Conv.[factor_b], Posc_Conv.[factor_c], Posc_Conv.[factor_d], " _
    & "Posc_Conv.Unit_Id From Posc_Conv ORDER BY " _
    & "Posc_Conv.[ref_customary_unit_of_measure]"
    
  Set rs_Posc = New ADODB.Recordset
  rs_Posc.CursorLocation = adUseClient
  Set cn = New ADODB.Connection
  Set cn = frmSetCategoryUnits.cnn
  cn.Open
  rs_Posc.Open ssql, cn, adOpenStatic, adLockBatchOptimistic, adCmdText
  Set rs_Posc.ActiveConnection = Nothing
  cn.Close
  
  MaxRow = rs_Posc.RecordCount
  MaxCol = 6
  abs_start = 1
  tdbgPOSC.ReBind
  If MaxRow > 0 Then
    rs_Posc.MoveLast
    tdbgPOSC.MoveLast
  End If
  
  Set rs_PoscClone = New ADODB.Recordset
  Set rs_PoscClone = rs_Posc.Clone
  
  
  Set rs_UnitsFilter = New ADODB.Recordset
  ssql = "SELECT DISTINCT Unit_Id FROM LU_Units ORDER BY Unit_Id"
  cn.Open
  rs_UnitsFilter.Open ssql, cn, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_UnitsFilter.ActiveConnection = Nothing
  cn.Close
  
  
' Get next primary key
  If rs_PoscClone.RecordCount > 0 Then
    rs_PoscClone.Sort = "Unit_Id ASC"
    rs_PoscClone.MoveLast
    m_Unit_ID = rs_PoscClone![Unit_Id] + 1
    rs_PoscClone.Sort = "ref_customary_unit_of_measure ASC"
  Else
    m_Unit_ID = 1
  End If
  
 
End Sub

Private Sub cmdClose_Click()
  If tdbgPOSC.DataChanged Then tdbgPOSC.Update
  If DataChanged Then
    cn.Open
    Set rs_Posc.ActiveConnection = cn
    rs_Posc.UpdateBatch
    Set rs_Posc.ActiveConnection = Nothing
    cn.Close
  End If
   
  Unload Me
   
End Sub

Private Sub cmdDelete_Click()
    Dim iresp As Integer
    
    iresp = MsgBox("Are you sure?", vbQuestion + vbYesNo, "Confirm Delete?")
    If iresp = vbYes Then
      MaxRow = MaxRow - 1
      rs_Posc.Delete
      Set rs_PoscClone = rs_Posc.Clone
      DataChanged = True
      tdbgPOSC.ApproxCount = MaxRow
      tdbgPOSC.ReBind
      If MaxRow > 0 Then
        rs_Posc.MoveFirst
        tdbgPOSC.MoveFirst
      End If
    End If
End Sub

Private Sub Form_Load()

  RefetchData
 
End Sub



Private Sub Form_Resize()
  If WindowState <> vbMinimized Then
    cmdClose.Move Me.Width - cmdClose.Width - 100, 0, cmdClose.Width, cmdClose.Height
    cmdHelp.Move Me.ScaleWidth - cmdHelp.Width - 50 - cmdClose.Width - 50, 0, cmdHelp.Width, cmdHelp.Height
    cmdPreview.Move Me.ScaleWidth - cmdHelp.Width - 50 - cmdPreview.Width _
      - 50 - cmdClose.Width - 50, 0, cmdPreview.Height
    tdbgPOSC.Move 0, Picture1.Height, _
      Me.ScaleWidth, Me.ScaleHeight - Picture1.Height
  End If
End Sub



Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  rs_Posc.Close
  Set rs_Posc = Nothing
  rs_PoscClone.Close
  Set rs_PoscClone = Nothing
  rs_UnitsFilter.Close
  Set rs_UnitsFilter = Nothing
  
End Sub



Private Sub tdbgPOSC_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)

  Select Case ColIndex
    Case 0
'
'     check unit name is unique
'
      rs_PoscClone.Filter = "[ref_customary_unit_of_measure]='" & tdbgPOSC.Columns(0) & "'"
      If Not rs_PoscClone.EOF Then
        MsgBox "This name already exists.", vbOKOnly
        Cancel = True
      End If
'
'   SI unit name must not be blank
    Case 1
      If Len(Trim(tdbgPOSC.Columns(1))) = 0 Then
        MsgBox "This field must not be blank."
        Cancel = True
      End If
'
'   Remaining fields are numeric
    Case 2, 3, 4
      If Not IsNumeric(tdbgPOSC.Columns(ColIndex)) Then
        MsgBox "Field must be numeric"
        Cancel = True
      End If
  End Select
  
    
End Sub

Private Sub tdbgPOSC_Error(ByVal DataError As Integer, Response As Integer)
    Dim lError As Long
    
    If DataError = 16389 Then
        Response = 0  'data error generated by cancel delete
    Else
        lError = DataError
        LogError lError, tdbgPOSC.ErrorText, Me.Name & ".tdbgPosc_Error (TrueDBGrid)"
        Response = 0
    End If
    
End Sub

Private Sub tdbgPOSC_HeadClick(ByVal ColIndex As Integer)
  
  
  Select Case ColIndex
    Case 0
      rs_Posc.Sort = "[ref_customary_unit_of_measure],[ref_si_unit_of_measure]"
    Case 1
      rs_Posc.Sort = "[ref_si_unit_of_measure],[ref_customary_unit_of_measure]"
  End Select
  
  tdbgPOSC.ReBind
  
End Sub

Private Sub tdbgPOSC_KeyPress(KeyAscii As Integer)
   If KeyAscii = 17 Then
     tdbgPOSC.EditActive = True
  End If
End Sub



Private Sub tdbgPOSC_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  If Val(tdbgPOSC.Bookmark) > 0 Then
    rs_Posc.AbsolutePosition = Val(tdbgPOSC.Bookmark)
    rs_UnitsFilter.Filter = "[Unit_Id]=" & rs_Posc![Unit_Id]
    cmdDelete.Enabled = rs_UnitsFilter.RecordCount = 0
  End If

End Sub

Private Sub tdbgPOSC_SelChange(Cancel As Integer)
  tdbgPOSC.SetFocus
End Sub

Private Sub tdbgPOSC_UnboundAddData(ByVal RowBuf As TrueOleDBGrid60.RowBuffer, NewRowBookmark As Variant)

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
            NewVal = tdbgPOSC.Columns(i).DefaultValue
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
        rs_Posc.Update
        DataChanged = True
    End If
   
   
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgPOSC_UnboundAddData"
    Resume exit_sub
 
End Sub

Private Sub tdbgPOSC_UnboundReadDataEx(ByVal RowBuf As TrueOleDBGrid60.RowBuffer, StartLocation As Variant, ByVal offset As Long, ApproximatePosition As Long)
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
    tdbgPOSC.ApproxCount = MaxRow
     
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgPosc_UnboundReadDataEx"
    Resume exit_sub
  
End Sub

Private Sub tdbgPOSC_UnboundWriteData(ByVal RowBuf As TrueOleDBGrid60.RowBuffer, WriteLocation As Variant)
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
        rs_Posc.Update
        DataChanged = True
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgSecurity_UnboundWriteData"
    Resume exit_sub
  
End Sub

Private Sub tdbgPOSC_Validate(Cancel As Boolean)
  If Len(Trim(tdbgPOSC.Columns(0))) = 0 And _
     Len(tdbgPOSC.Columns(1)) = 0 And _
     Len(tdbgPOSC.Columns(2)) = 0 And _
     Len(tdbgPOSC.Columns(3)) = 0 And _
     Len(tdbgPOSC.Columns(4)) = 0 And _
     Len(tdbgPOSC.Columns(5)) = 0 Then
     Exit Sub
   End If
   
  If Len(Trim(tdbgPOSC.Columns(0))) = 0 Then
      MsgBox "Reference Unit Name must be completed."
      Cancel = True
   ElseIf Len(tdbgPOSC.Columns(1)) = 0 Then
      MsgBox "SI Unit Name must be completed."
      Cancel = True
   ElseIf Len(tdbgPOSC.Columns(2)) = 0 Then
      MsgBox "Factor A must be completed."
      Cancel = True
   ElseIf Len(tdbgPOSC.Columns(3)) = 0 Then
      MsgBox "Factor B must be completed."
      Cancel = True
   ElseIf Len(tdbgPOSC.Columns(4)) = 0 Then
      MsgBox "Factor C must be completed."
      Cancel = True
   ElseIf Len(tdbgPOSC.Columns(5)) = 0 Then
      MsgBox "Factor D must be completed."
      Cancel = True
   End If
   

End Sub
