VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmContractorType 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Maintain Contractor Services"
   ClientHeight    =   4680
   ClientLeft      =   1020
   ClientTop       =   1725
   ClientWidth     =   4410
   ControlBox      =   0   'False
   HelpContextID   =   40
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4680
   ScaleWidth      =   4410
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   3090
      TabIndex        =   0
      Top             =   4200
      Width           =   1215
   End
   Begin TrueDBGrid80.TDBGrid tdbgContType 
      Height          =   3975
      Left            =   120
      OleObjectBlob   =   "frmContractorType.frx":0000
      TabIndex        =   1
      Top             =   120
      Width           =   4185
   End
End
Attribute VB_Name = "frmContractorType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsContType As ADODB.Recordset
Private ThisModule As String
Private DataChanged As Boolean

Private NewContTypeID As String


Private Function DeleteRow(Bookmark As Variant) As Boolean
'DeleteRow is called to logically delete a record
'(row) from the array.  The row to be deleted is
'given by the Bookmark parameter.

Dim i As Long, Index As Long
Dim j As Integer

    On Error GoTo err_handler

    'Figure out which row index the bookmark refers to
    Index = IndexFromBookmark(Bookmark, 0)
      
    If Index < abs_Start Or Index >= MaxRow + abs_Start Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow = False
        Exit Function
    End If
    
    'Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
      
    rsContType.AbsolutePosition = Index
    
    rsContType.Delete
    
    DeleteRow = True
    DataChanged = True
    
    'update parent hole combo
    'SetParentHoleCombo
  
    
    'Calibrate scroll bars based on new dataset size
    tdbgContType.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    ThisModule = Me.Name & ".DeleteRow"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_function

End Function


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim Index As Long
Dim bm As Variant
    
    On Error GoTo err_handler
        
    'Figure out which recordset row the bookmark refers to
    'Index = IndexFromBookmark(Bookmark, abs_Start)
    Index = IndexFromBookmark(Bookmark, 0)
    
    If Index < abs_Start Or Index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        On Error Resume Next
        bm = rsContType.Bookmark
        On Error GoTo err_handler
        
        rsContType.AbsolutePosition = Index
     
        If Col >= 0 And Col <= (MaxCol - 1) Then
            GetUserData = rsContType.Fields(Col).Value
        End If
        
        On Error Resume Next
        rsContType.Bookmark = bm
        
    End If
    
exit_function:
    Exit Function
  
err_handler:
    ThisModule = Me.Name & ".GetUserData"
    LogError Err.Number, Err.Description, ThisModule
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
    GetNewBookmark = MakeBookmark(MaxRow + abs_Start)
    
    'Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
  
    'Add a new row to the dataset
    
    rsContType.AddNew
 
    On Error Resume Next  'next statement sometimes fires a spurious FieldChangeCompleteError

retry:
    NewContTypeID = CreateGUID
    rsContType![ContractorTypeID] = NewContTypeID
    If Err.Number = -2147217887 Then
        'in FieldChangeCompleteError event adStatus argument is set to
        'adStatusErrorsOcurred, yet pError object is not set!
        'try again with a new guid
        Err.Clear
        GoTo retry
    End If
    
    On Error GoTo err_handler
    'rsContType!DataSourceID = Cur_DataSource
    rsContType.Update
    
    
    '
    'Calibrate the scroll bars based on the new dataset
    'size.
    tdbgContType.ApproxCount = MaxRow
    
exit_function:
    Exit Function
    
err_handler:
    ThisModule = Me.Name & ".GetNewBookmark"
    LogError Err.Number, Err.Description, ThisModule
    
    Resume exit_function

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
    
    If Index < abs_Start Or Index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null
        ' to indicate failure
        StoreUserData = False
    Else
       
       rsContType.AbsolutePosition = Index
  '    rsSideTrack.Edit
       DataChanged = True
       Select Case Col
            Case 0: rsContType![ContractorTypeID] = IIf(Len(Userval) = 0, Null, Userval)
            'Case 1: rsContType![DataSourceID] = IIf(Len(Userval) = 0, Null, Userval)
            Case 2: rsContType![ContractorType] = IIf(Len(Userval) = 0, Null, Userval)
            Case Else
            ' this should not have happened!
        End Select
    
       
        StoreUserData = True
        'If Col = 1 Then SetParentHoleCombo
       
    End If
    
exit_function:
    Exit Function
    
err_handler:
    ThisModule = Me.Name & ".StoreUserData"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_function
    
End Function

              
Private Sub btnClose_Click()
    
    If DataChanged Then
        cnRweb.Open
        rsContType.ActiveConnection = cnRweb
        rsContType.UpdateBatch
        Set rsContType.ActiveConnection = Nothing
        'cnRweb.Close
        'UpdateParentHoles
    End If
    
    If cnRweb.State <> adStateClosed Then
        cnRweb.Close
    End If
    
    Unload Me
End Sub


Private Sub Form_Load()
Dim objColumn As TrueDBGrid80.Column
 
Dim sSQL As String
 
    On Error GoTo err_handler
  
    With tdbgContType
        .HeadLines = 1
        .HeadingStyle.BackColor = vb3DFace
        .HeadingStyle.Font.Bold = False

        'Setup read-write security
        .AllowAddNew = bWriteOK
        .AllowDelete = bWriteOK
        .AllowUpdate = bWriteOK
    End With
  
    With tdbgContType
        Do While .Columns.Count > 0
            .Columns.Remove 0
        Loop
        
        'ContractorTypeID
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = False
            .Locked = True
            .AllowSizing = False
            .Caption = "ID"
        End With
    
        'ContractorType
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = False
            .AllowSizing = False
            .Caption = "Contractor Service"
        End With
    End With
    
    With tdbgContType.Splits(0)
        'Do While .Columns.Count > 0
        '    .Columns.Remove 0
        'Loop
        
        'ContractorTypeID
        'tdbgContType.Columns.Add 0
        '.Columns.Add 0
        '.Columns(0).Visible = False
        '.Columns(0).Locked = True
        '.Columns(0).AllowSizing = False
        '.Columns(0).Caption = "ID"
        
        'DataSource
      '  .Columns(1).Visible = False
      '  .Columns(1).Locked = True
      '  .Columns(1).AllowSizing = False
        
        'ContractorType
        '.Columns.Add 1
        '.Columns(1).Visible = True
        '.Columns(1).Locked = False
        '.Columns(1).AllowSizing = False
        '.Columns(1).Caption = "Contractor Service"
        
        .Columns(1).Width = tdbgContType.Width - .Columns(1).Left - .VScrollWidth - (Screen.TwipsPerPixelX * 3)
    End With
    
    
    MaxCol = 2
    DataChanged = False
  
    'sSQL = "SELECT ContractorTypeID, DataSourceID, ContractorType "
    sSQL = "SELECT ContractorTypeID, ContractorType " _
        & " FROM LU_ContractorTypes "
        '& " WHERE DataSourceID = " & SqlChar(Cur_DataSource)
    sSQL = sSQL & " ORDER BY ContractorType "
      
    Set rsContType = New ADODB.Recordset
    cnRweb.Open
    rsContType.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsContType.Properties("Update Criteria") = adCriteriaKey
    Set rsContType.ActiveConnection = Nothing
    cnRweb.Close
    
    MaxRow = rsContType.RecordCount
    tdbgContType.Rebind
    tdbgContType.ApproxCount = MaxRow
    
    
    If MaxRow > 0 Then
        rsContType.MoveFirst
        tdbgContType.Bookmark = MakeBookmark(rsContType.AbsolutePosition)
    End If
  
  
exit_sub:
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".Form_Load"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub


Private Sub Form_Unload(Cancel As Integer)
    
    If Not (rsContType Is Nothing) Then
        Set rsContType = Nothing
    End If
    
    If cnRweb.State <> adStateClosed Then
        cnRweb.Close
    End If
End Sub



Private Sub tdbgContType_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If Len(Trim(tdbgContType.Columns(ColIndex))) = 0 And ColIndex <> 0 Then
        Exit Sub
    End If
  
    Select Case ColIndex
        'Case 2, 3, 4, 5, 6
        '    If Not IsNumeric(tdbgSideTrack.Columns(ColIndex)) Then
        '        MsgBox "This field must have a numeric value", vbOKOnly, "Input Error"
        '        Cancel = True
        '    End If
        Case 2  'ContractorType
            If Len(Trim(tdbgContType.Columns(ColIndex))) = 0 Then
                MsgBox "This field must not be empty or blank", vbOKOnly, "Input Error"
                Cancel = True
            End If
        Case Else
        '
    End Select
  
End Sub


Private Sub tdbgContType_BeforeDelete(Cancel As Integer)
Dim sMsg As String

    sMsg = "Delete Contractor Type '" & Trim$(tdbgContType.Columns(2)) & "'?"
    If MsgBox(sMsg, vbQuestion + vbOKCancel, "Confirm Delete?") = vbCancel Then
        Cancel = -1
        Exit Sub
    End If
    
End Sub


Private Sub tdbgContType_Error(ByVal DataError As Integer, response As Integer)
    If DataError = 16389 Then
        response = 0  'data error generated by cancel delete
    Else
        MsgBox "Error from True DBGrid: " & tdbgContType.ErrorText
        response = 0
    End If
End Sub


Private Sub tdbgContType_KeyPress(KeyAscii As Integer)
    If KeyAscii = 17 Then
        tdbgContType.EditActive = True
    End If
End Sub


Private Sub tdbgContType_LostFocus()
      If tdbgContType.DataChanged Then tdbgContType.Update
End Sub


Private Sub tdbgContType_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

'  Dim rpos As Long
'
'  On Error GoTo err_handler
'
'  rpos = IndexFromBookmark(tdbgSideTrack.GetBookmark(0), 0)
'
'  If rpos >= abs_Start Then _
'      rsSideTrack.AbsolutePosition = rpos
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  ThisModule = Me.Name & ".tdbgSideTrack_RowColChange"
'  LogError Err.Number, Err.Description, ThisModule
'  Resume exit_sub
  
End Sub


Private Sub tdbgContType_SelChange(Cancel As Integer)


    tdbgContType.SetFocus
  
 ' Dim rpos As Long
 '
 ' On Error GoTo err_handler
 '
 ' tdbgSideTrack.SetFocus
 ' rpos = IndexFromBookmark(tdbgSideTrack.GetBookmark(0), 0)
 '
 ' If rpos >= abs_Start Then _
 '   rsSideTrack.AbsolutePosition = rpos
 '
'exit_sub:
'  Exit Sub
'
'err_handler:
 ' ThisModule = Me.Name & ".tdbgSideTrack_SelChange"
'  LogError Err.Number, Err.Description, ThisModule
  
End Sub


Private Sub tdbgContType_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
  
Dim i As Integer, non_null As Integer, icount As Integer
Dim NewVal As Variant
    
    On Error GoTo err_handler
    
'   Create a new row in the array and get a bookmark for
'   the new row
    NewRowBookmark = GetNewBookmark()

'x    NewSideTrackParentID = HoleId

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
            NewVal = tdbgContType.Columns(i).DefaultValue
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
                Exit Sub          ' It failed, so exit the event.
            Else
'x                If i = 1 Then
'x                    NewSideTrackParentID = NewVal
'x                End If
                icount = icount + 1  'count successful column changes
            End If
        End If
    Next i
  
    If icount > 0 Then
        rsContType.Update
        DataChanged = True
    End If
   
       
    'tdbgContType.Enabled = False
    
exit_sub:
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".tdbgContType_UnboundAddData"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub


Private Sub tdbgContType_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null

End Sub


Private Sub tdbgContType_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
  
Dim ColIndex As Integer, j As Integer
Dim RowsFetched As Integer, i As Long
Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler
    
    RowsFetched = 0
      
    For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, OffSet + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        ' Place the record data into the row buffer
        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.Value(i, j) = GetUserData(Bookmark, ColIndex)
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
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
        ApproximatePosition = NewPosition
    tdbgContType.ApproxCount = MaxRow
     
exit_sub:
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".tdbgContType_UnboundReadDataEx"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub tdbgContType_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
  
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
        rsContType.Update
        DataChanged = True
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".tdbgContType_UnboundWriteData"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    
End Sub
