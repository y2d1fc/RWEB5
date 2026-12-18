VERSION 5.00
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Begin VB.Form frmAddUser 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add User"
   ClientHeight    =   3195
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8820
   Icon            =   "frmAddUser.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   8820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisHelp   =   -1  'True
   Begin TrueDBGrid60.TDBGrid tdbgSecurity 
      Height          =   2655
      Left            =   0
      OleObjectBlob   =   "frmAddUser.frx":0442
      TabIndex        =   2
      Top             =   0
      Width           =   8775
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   7800
      TabIndex        =   1
      Top             =   2760
      Width           =   975
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6240
      TabIndex        =   0
      Top             =   2760
      Width           =   975
   End
End
Attribute VB_Name = "frmAddUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const abs_start = 1

Public ConnectionString As String
Public ErrorNumber As Long
Public ErrorMsg As String

Private DataChanged As Boolean
Private MaxRow As Long
Private MaxCol As Integer
Private rs_Security As ADODB.Recordset
Private rs_Clone As ADODB.Recordset
Private rs_LU As ADODB.Recordset
Private cnn As ADODB.Connection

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
      
    rs_Security.AbsolutePosition = Index
    
    rs_Security.Delete
    
    DeleteRow = True
    DataChanged = True
    
  
    'Calibrate scroll bars based on new dataset size
    tdbgSecurity.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DeleteRow"
    Resume exit_function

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
                
        rs_Security.AbsolutePosition = Index
     
        Select Case Col
            Case 0, 1: getuserdata = rs_Security![sec_Type]
            Case 2: getuserdata = rs_Security![sec_UserName]
            Case 3: getuserdata = rs_Security![sec_Password]
            Case 4: getuserdata = Format(rs_Security![sec_DateCreated], "dd-Mmm-yyyy")
            Case 5: getuserdata = rs_Security![sec_Remarks]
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


Private Function GetNewBookmark() As Variant
'GetNewBookmark is called when we need to create a
'bookmark for a newly added record (row), in tdbgrid.

    Dim NewUserID As String

    On Error GoTo err_handler

    'Since the grid row index of the last record is
    '(MaxRow), the next available index for the row
    'to be added is (MaxRow+1), so create a bookmark for
    'the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_start)
    
    'Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
  
    'Add a new row to the dataset
    
    rs_Security.AddNew
 
    On Error Resume Next  'next statement sometimes fires a spurious FieldChangeCompleteError

retry:
    NewUserID = CreateGUID
    rs_Security![sec_User] = NewUserID
    If Err.Number = -2147217887 Then
        'in FieldChangeCompleteError event adStatus argument is set to
        'adStatusErrorsOcurred, yet pError object is not set!
        'try again with a new guid
        Err.Clear
        GoTo retry
    End If
    
    On Error GoTo err_handler
    rs_Security![sec_DateCreated] = Now
    
    
    
    '
    'Calibrate the scroll bars based on the new dataset
    'size.
    tdbgSecurity.ApproxCount = MaxRow
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"
    
    Resume Next 'exit_function

End Function
Private Function GetRelativeBookmark(Bookmark As Variant, _
        OffSet As Long) As Variant
' GetRelativeBookmark is used to get a bookmark for a
' row that is a specified number of rows away from the
' given row. Offset specifies the number of rows to
' move. A positive Offset indicates that the desired
' row is after the one referred to by Bookmark, and a
' negative Offset means it is before the one referred
' to by Bookmark.
    
    Dim Index As Long
    
' Compute the row index for the desired row
    Index = IndexFromBookmark(Bookmark, OffSet)

    If Index < abs_start Or Index >= MaxRow + abs_start Then
        ' Index refers to a row before the first or after
        ' the last, so just return Null.
        GetRelativeBookmark = Null
    Else
        GetRelativeBookmark = MakeBookmark(Index)
    End If
End Function
Private Function IndexFromBookmark(Bookmark As Variant, _
        OffSet As Long) As Long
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
        If OffSet < 0 Then
            ' Bookmark refers to EOF. Since (MaxRow - 1)
            ' is the index of the last record, we can use
            ' an index of (MaxRow) to represent EOF.
            Index = MaxRow + OffSet + abs_start
        Else
            ' Bookmark refers to BOF. Since 0 is the index
            ' of the first record, we can use an index of
            ' -1 to represent BOF.
            Index = -1 + OffSet + abs_start
        End If
    Else
        ' Convert string to long integer
        Index = Val(Bookmark) + OffSet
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
Private Sub LogError(err_no As Long, err_desc As String, module_name As String, Optional err_severity As Integer)
  Dim msg As String
  
  
  
  If Not IsMissing(err_severity) Then
    Select Case err_severity
      Case 1
         msg = "Please contact Stenning.  A fatal error has occurred.  This application will close." _
           & Chr(13) & Chr(13) & "Error " & err_no & " from " & module_name & ": " & err_desc
         MsgBox msg, vbCritical + vbOKOnly, "Unexpected Error"
      Case Else
         msg = "Please contact Stenning.  Error " & err_no & " from " & module_name & ": " & err_desc
         MsgBox msg, vbOKOnly, "Unexpected Error"
      End Select
  Else
    msg = "Please contact Stenning.  Error " & err_no & " from " & module_name & ": " & err_desc
    MsgBox msg, vbOKOnly, "Unexpected Error"
  End If
  
 
  
  App.LogEvent Now & ": Error " & err_no & " from " & module_name & ": " & err_desc
  Exit Sub
  
End Sub
Private Function MakeBookmark(Index As Long) As Variant

' This support function is used only by the tdbgrid
' support functions. It is not used directly by the
' unbound events. It is a good idea to create a
' MakeBookmark function such that all bookmarks can be
' created in the same way. Thus the method by which
' bookmarks are created is consistent and easy to
' modify. This function creates a bookmark when given
' an array row index.

' Since we have data stored in an array, we will just
' use the array index as our bookmark. We will convert

' it to a string first, using the CStr function.
     
    MakeBookmark = CStr(Index)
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
       
       rs_Security.AbsolutePosition = Index
  '    rs_Security.Edit
       DataChanged = True
       Select Case Col
            Case 0
               rs_Security![sec_Type] = Userval
               rs_LU.Filter = "[sec_Type] = '" & Userval & "'"
               rs_Security![sec_Level] = rs_LU![sec_Level]
            Case 1:
            Case 2: rs_Security![sec_UserName] = Userval
            Case 3: rs_Security![sec_Password] = Userval
            Case 4: rs_Security![sec_DateCreated] = Userval
            Case 5: rs_Security![sec_Remarks] = IIf(Len(Userval) = 0, Null, Userval)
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

Private Sub cmdCancel_Click()
  Me.Visible = False
End Sub

Private Sub cmdOK_Click()

  If tdbgSecurity.DataChanged Then tdbgSecurity.Update

  If DataChanged Then
    cnn.Open
    Set rs_Security.ActiveConnection = cnn
    rs_Security.UpdateBatch
    Set rs_Security.ActiveConnection = Nothing
    cnn.Close
    rs_Security.Close
    Set rs_Security = Nothing
    Set cnn = Nothing
  End If
  
  Me.Visible = False

End Sub



Public Sub Initialise()
  
  Dim ssql As String
  Dim cItem As TrueDBGrid60.ValueItem
  
  On Error GoTo err_handler
  
  Set cnn = New ADODB.Connection
  cnn.ConnectionString = ConnectionString
  cnn.Open
  Set rs_Security = New ADODB.Recordset
  rs_Security.CursorLocation = adUseClient
    
  ssql = "SELECT sec_User, sec_Type, sec_Level, sec_UserName, sec_Password, " _
    & "sec_DateCreated, sec_Remarks From tblSecurity_User ORDER BY sec_UserName"
    
  rs_Security.Open ssql, cnn, adOpenStatic, adLockBatchOptimistic, adCmdText
  Set rs_Security.ActiveConnection = Nothing
  cnn.Close
 
  rs_Security.Properties("Update Criteria") = adCriteriaKey
  Set rs_Clone = New ADODB.Recordset
  Set rs_Clone = rs_Security
 
 
' set up grid
  Set rs_LU = New ADODB.Recordset
  rs_LU.CursorLocation = adUseClient
  ssql = "SELECT sec_Type, sec_Level, sec_Label From LU_Sec_UserType ORDER BY sec_Label"
  cnn.Open
  rs_LU.Open ssql, cnn, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs_LU.ActiveConnection = Nothing
  cnn.Close
  
  tdbgSecurity.Columns(0).ValueItems.Clear
  tdbgSecurity.Columns(1).ValueItems.Clear
  tdbgSecurity.Columns(0).ValueItems.Translate = True
  tdbgSecurity.Columns(1).ValueItems.Translate = True
  tdbgSecurity.Columns(0).ValueItems.Presentation = dbgComboBox
  Set cItem = New TrueDBGrid60.ValueItem
  
  Do While Not rs_LU.EOF
    cItem.Value = rs_LU!sec_Type
    cItem.DisplayValue = rs_LU!sec_Label
    tdbgSecurity.Columns(0).ValueItems.Add cItem
    cItem.Value = rs_LU!sec_Type
    cItem.DisplayValue = rs_LU!sec_Level
    tdbgSecurity.Columns(1).ValueItems.Add cItem
    rs_LU.MoveNext
  Loop
  
  MaxCol = 6
  MaxRow = rs_Security.RecordCount
  tdbgSecurity.ReBind
  If MaxRow > 0 Then
    rs_Security.MoveLast
    tdbgSecurity.Bookmark = MakeBookmark(rs_Security.AbsolutePosition)
  End If
 
  DataChanged = False
  ErrorMsg = ""
  ErrorNumber = 0
 
   
exit_sub:
  Exit Sub
  
err_handler:
  ErrorNumber = Err.Number
  ErrorMsg = Err.Description
  Err.Clear
  GoTo exit_sub
  
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Dim lresp As Long
' If the Close button was pressed, hide the
   '   dialog box instead of unloading it.
   If UnloadMode = vbFormControlMenu Then
      If DataChanged Then
        lresp = MsgBox("Save Changes?", vbYesNo)
        If lresp = vbYes Then
          cnn.Open
          Set rs_Security.ActiveConnection = cnn
          rs_Security.UpdateBatch
          Set rs_Security.ActiveConnection = Nothing
          cnn.Close
        End If
      End If
      Cancel = True
      Me.Visible = False
   End If
   
End Sub





Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  rs_Security.Close
  Set rs_Security = Nothing
  rs_LU.Close
  Set rs_LU = Nothing
  Set cnn = Nothing
End Sub

Private Sub tdbgSecurity_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
 If Len(Trim(tdbgSecurity.Columns(ColIndex))) = 0 And ColIndex <> 0 Then
        Exit Sub
    End If
  
    Select Case ColIndex
        Case 0
           If tdbgSecurity.Columns(0).Value = "ADMIN" Then
           ' test there are no other admin users
             rs_Clone.Filter = "[sec_Type] = 'ADMIN'"
             If rs_Clone.RecordCount > 0 Then
               If rs_Clone.AbsolutePosition <> Val(tdbgSecurity.GetBookmark(0)) Then
                 MsgBox "You can only have one Administrator."
                 Cancel = True
               End If
             End If
           ElseIf tdbgSecurity.Columns(0).Value = "OPS" Then
           ' test there are no other Ops Geologists
             rs_Clone.Filter = "[sec_Type] = 'OPS'"
             If rs_Clone.RecordCount > 0 Then
               If rs_Clone.AbsolutePosition <> Val(tdbgSecurity.GetBookmark(0)) Then
                 MsgBox "You can only have one Ops Geologist."
                 Cancel = True
               End If
             End If
           Else
             tdbgSecurity.Columns(1).Value = tdbgSecurity.Columns(0).Value
           End If
        Case 1, 2
            If Len(Trim(tdbgSecurity.Columns(ColIndex))) = 0 Then
                MsgBox "This field must not be empty or blank", vbOKOnly, "Input Error"
                Cancel = True
            End If
        Case Else
        '
    End Select
End Sub

Private Sub tdbgSecurity_BeforeDelete(Cancel As Integer)
Dim sMsg As String

    sMsg = "Delete User " & Trim$(tdbgSecurity.Columns(2)) & "?"
    If MsgBox(sMsg, vbQuestion + vbOKCancel, "Confirm Delete?") = vbCancel Then
        Cancel = -1
        Exit Sub
    End If
    
End Sub

Private Sub tdbgSecurity_Error(ByVal DataError As Integer, Response As Integer)
    Dim lError As Long
    
    If DataError = 16389 Then
        Response = 0  'data error generated by cancel delete
    Else
        lError = DataError
        LogError lError, tdbgSecurity.ErrorText, Me.Name & ".tdbgSecurity_Error (TrueDBGrid)"
        Response = 0
    End If
End Sub

Private Sub tdbgSecurity_KeyPress(KeyAscii As Integer)
    If KeyAscii = 17 Then
        tdbgSecurity.EditActive = True
    End If
End Sub

Private Sub tdbgSecurity_LostFocus()
  If tdbgSecurity.DataChanged Then tdbgSecurity.Update
End Sub

Private Sub tdbgSecurity_SelChange(Cancel As Integer)
  tdbgSecurity.SetFocus
End Sub

Private Sub tdbgSecurity_UnboundAddData(ByVal RowBuf As TrueDBGrid60.RowBuffer, NewRowBookmark As Variant)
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
            NewVal = tdbgSecurity.Columns(i).DefaultValue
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
        rs_Security.Update
        DataChanged = True
    End If
   
   
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgSecurity_UnboundAddData"
    Resume exit_sub
End Sub

Private Sub tdbgSecurity_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null
    
End Sub

Private Sub tdbgSecurity_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid60.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
        ApproximatePosition = NewPosition
    tdbgSecurity.ApproxCount = MaxRow
     
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgSecurity_UnboundReadDataEx"
    Resume exit_sub
  
End Sub

Private Sub tdbgSecurity_UnboundWriteData(ByVal RowBuf As TrueDBGrid60.RowBuffer, WriteLocation As Variant)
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
        rs_Security.Update
        DataChanged = True
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgSecurity_UnboundWriteData"
    Resume exit_sub
End Sub





