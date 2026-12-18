VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmDocMinorCategoryMaint 
   Caption         =   "Maintain Minor Categories"
   ClientHeight    =   5730
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11910
   Icon            =   "frmDocMinorCategoryMaint.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5730
   ScaleWidth      =   11910
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   435
      Left            =   0
      ScaleHeight     =   375
      ScaleWidth      =   11850
      TabIndex        =   3
      Top             =   0
      Width           =   11910
      Begin VB.ComboBox cboPrimaryCat 
         Height          =   315
         Left            =   1380
         TabIndex        =   4
         Text            =   "cboPrimaryCat"
         Top             =   0
         Width           =   2685
      End
      Begin VB.Label Label1 
         Caption         =   "Primary Category"
         Height          =   240
         Left            =   60
         TabIndex        =   5
         Top             =   60
         Width           =   1275
      End
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   8850
      TabIndex        =   1
      Top             =   5370
      Width           =   1215
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      Enabled         =   0   'False
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   5340
      Width           =   1215
   End
   Begin TrueDBGrid80.TDBGrid DataGrid 
      Height          =   4815
      Left            =   0
      OleObjectBlob   =   "frmDocMinorCategoryMaint.frx":0442
      TabIndex        =   2
      Top             =   420
      Width           =   10035
   End
End
Attribute VB_Name = "frmDocMinorCategoryMaint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsMinor As ADODB.Recordset
Dim rsClone As ADODB.Recordset

Private Const C_MAIN_CAT_NAME = "Main Cat."

Private DataChanged As Boolean
Private bInTrans As Boolean
Private PrimaryArr() As String

Private mvarPrimaryId As String   'Current Primary Category Id

Private Sub DoBatchUpdate()
    Dim sSQL As String
    Dim adoErrs As ADODB.Errors
    
    On Error GoTo err_handler
    
    If DataChanged Then
          RWEB_Open
          
          Set rsMinor.ActiveConnection = cnRweb
          cnRweb.BeginTrans
          bInTrans = True
          rsMinor.UpdateBatch
          cnRweb.CommitTrans
          bInTrans = False
          Set rsMinor.ActiveConnection = Nothing
          DataChanged = False
        
    End If
  
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
  
  If bInTrans Then
    On Error Resume Next
    cnRweb.RollbackTrans
    On Error GoTo err_handler
  End If
  Resume exit_sub
  
    
End Sub

Public Function InitForm() As Boolean
    Dim sSQL As String
    Dim lVar As Long
    Dim iVar As Long
    Dim objColumn As TrueDBGrid80.Column
    Dim bAllOK As Boolean

    On Error GoTo err_handler

    With DataGrid
        Do While .Columns.Count > 0
            .Columns.Remove 0
        Loop
        
        'CatMinorID
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = False
            .Locked = False
            .AllowSizing = False
            .Caption = "Minor Cat. Id"
            .DataWidth = 0
            .Width = 0
        End With
        
        'CatMainName (and ID)
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = False
            .AllowSizing = True
            .Caption = C_MAIN_CAT_NAME
            .DataWidth = 50
            .Width = 1500
        End With
       
       'CatMinorName
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = False
            .AllowSizing = True
            .Width = 1500
            .Caption = "Minor Cat."
            .DataWidth = 50
        End With
        
       'CatMinorDesc
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Description"
            .DataWidth = 200
            .Width = 4500
        
        End With
        
       'CatMinorSeqNo
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Sequence"
            .DataWidth = 0
            .Width = 1000
        End With
        
        'CatID - Primary Category ID
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = False
            .Locked = True
            .AllowSizing = False
            .Caption = "CatID"
            .DataWidth = 0
            .Width = 0
        End With
       
        
    End With
    
    MaxCol = 6
    
    'Build up SQL for Grid (Minor info)
    DataChanged = False
    bInTrans = False
    
    SetupPrimaryCatCombo
    SetupMainCatCombo DataGrid.Columns(C_MAIN_CAT_NAME)
    
    SetupGridRecordSet
    
    bAllOK = True
    
exit_sub:
    InitForm = bAllOK
    RWEB_Close
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitForm"
    bAllOK = False
    Resume Next
    
End Function
Private Sub SetupGridRecordSet()
    Dim sSQL As String
    
    On Error GoTo err_handler
    
    sSQL = "SELECT    CatMinorID, CatMainID, CatMinorSeqNo, CatMinorName, CatMinorDesc, CatID" _
      & "   FROM      LU_Doc_Cat_Minor " _
      & "   WHERE     CatID = " & SqlChar(mvarPrimaryId) _
      & "   ORDER BY  CatMinorSeqNo"
      
      
    If Not rsMinor Is Nothing Then rsMinor.Close
    Set rsMinor = Nothing
    Set rsMinor = New ADODB.Recordset
    RWEB_Open
    Set rsMinor.ActiveConnection = cnRweb
    rsMinor.CursorLocation = adUseClient
    rsMinor.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsMinor.Properties("Update Criteria") = adCriteriaKey
    Set rsMinor.ActiveConnection = Nothing
   RWEB_Close
    
    MaxRow = rsMinor.RecordCount
    DataGrid.HoldFields
    DataGrid.Rebind
    DataGrid.ApproxCount = MaxRow
    
    If MaxRow > 0 Then
        rsMinor.MoveFirst
        DataGrid.Bookmark = MakeBookmark(rsMinor.AbsolutePosition)
    End If

exit_sub:
   RWEB_Close
    Exit Sub
        
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordset"
    Resume exit_sub

End Sub

Private Function DeleteRow(Bookmark As Variant) As Boolean
'DeleteRow is called to logically delete a record
'(row) from the array.  The row to be deleted is
'given by the Bookmark parameter.

Dim i As Long, index As Long
Dim j As Integer

    On Error GoTo err_handler

    'Figure out which row index the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
      
    If index < abs_Start Or index >= MaxRow + abs_Start Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow = False
        Exit Function
    End If
    
    'Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
      
    rsMinor.AbsolutePosition = index
    
    rsMinor.Delete
    
    DataChanged = True
    DoBatchUpdate
    DeleteRow = True
    
    DataGrid.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DeleteRow"
    Resume exit_function

End Function


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long
Dim bm As Variant
    
    On Error GoTo err_handler
        
    'Figure out which recordset row the bookmark refers to
    'Index = IndexFromBookmark(Bookmark, abs_Start)
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        On Error Resume Next
        bm = rsMinor.Bookmark
        On Error GoTo err_handler
        
        rsMinor.AbsolutePosition = index
        
        Select Case Col
            Case 0: GetUserData = rsMinor![CatMinorId]
            Case 1: GetUserData = rsMinor![CatMainId]
            Case 2: GetUserData = rsMinor![CatMinorName]
            Case 3: GetUserData = rsMinor![CAtMinorDesc]
            Case 4: GetUserData = rsMinor![CatMinorSeqNo]
            'Case 6: GetUserData = rsMinor![CatID]
          
            Case Else
                'this should not have happened!
        End Select
        
        On Error Resume Next
        rsMinor.Bookmark = bm
        
    End If
    
exit_function:
    Exit Function
  
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
   End If
   Resume exit_function

End Function


Private Function GetNewBookmark() As Variant
'GetNewBookmark is called when we need to create a
'bookmark for a newly added record (row), in tdbgrid.
Dim lNewIntKey As Long
Dim rsKey As Recordset
Dim sSQL As String

    
    On Error GoTo err_handler
    
    'Since the grid row index of the last record is
    '(MaxRow), the next available index for the row
    'to be added is (MaxRow+1), so create a bookmark for
    'the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_Start)
    
    
    'Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
  
    'Add a new row to the dataset
    rsMinor.AddNew
 
    On Error Resume Next  'next statement sometimes fires a spurious FieldChangeCompleteError
    rsMinor.Fields("CatMinorId").Value = CreateGUID
    rsMinor.Fields("CatID").Value = PrimaryArr(cboPrimaryCat.ListIndex)
    rsMinor.Update
    
    'Calibrate the scroll bars based on the new dataset size.
    DataGrid.ApproxCount = MaxRow
    
exit_function:
    If Not (rsKey Is Nothing) Then
        Set rsKey = Nothing
    End If
    
    RWEB_Close
    
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"
    Resume Next 'exit_function

End Function

Private Function StoreUserData(Bookmark As Variant, Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

Dim index As Long
Dim lVar As Long

    On Error GoTo err_handler
    
    'Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null
        ' to indicate failure
        StoreUserData = False
    Else
       
        rsMinor.AbsolutePosition = index
        DataChanged = True
       
        Select Case Col
            Case 0: rsMinor![CatMinorId] = IIf(Len(Userval) = 0, Null, Userval)
            Case 1: rsMinor![CatMainId] = IIf(Len(Userval) = 0, Null, Userval)
            Case 2: rsMinor![CatMinorName] = IIf(Len(Userval) = 0, Null, Userval)
            Case 3: rsMinor![CAtMinorDesc] = IIf(Len(Userval) = 0, Null, Userval)
            Case 4: rsMinor![CatMinorSeqNo] = IIf(Len(Userval) = 0, Null, Userval)
            
            
            Case Else
            ' this should not have happened!
        End Select
       
        StoreUserData = True
       
    End If
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".StoreUserData"
    Resume exit_function
    
End Function

              
Private Sub btnClose_Click()
Dim bCanClose As Boolean
Dim bInTrans As Boolean

    On Error GoTo err_handler
    
    bCanClose = False
    DoBatchUpdate
    bCanClose = True
    
exit_sub:
    If Not (rsMinor.ActiveConnection Is Nothing) Then
        Set rsMinor.ActiveConnection = Nothing
    End If
    RWEB_Close
    
    If bCanClose = True Then
        Unload Me
    End If
    Exit Sub
    
err_handler:
    If bInTrans = True Then
        cnRweb.RollbackTrans
    End If
    If Err.Number = -2147217873 Then
        MsgBox "A record you are trying to insert already exsts in the system.", vbInformation, "Entry Duplication"
    Else
        LogError Err.Number, Err.Description, Me.Name & ".btnClose_Click"
    End If
    Resume exit_sub
    
End Sub


Private Sub btnDelete_Click()
    Dim sMsg As String
    Dim rpos As Variant
    Dim bDummy As Boolean
    Dim rsTest As ADODB.Recordset
    Dim sSQL As String
    
    
    On Error GoTo err_handler
  
    rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)
    If rpos > 0 Then
      rsMinor.AbsolutePosition = rpos
      sMsg = "Confirm Delete of Minor Category - " & rsMinor.Fields("CatMinorName").Value & "?"
      If MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete") = vbYes Then
        
        'Make sure you can delete the record
        sSQL = "SELECT COUNT(*) FROM Linked_Docs " & _
               "WHERE CatMinorId = " & SqlChar(rsMinor.Fields("CatMinorId").Value)
        Set rsTest = New ADODB.Recordset
        RWEB_Open
        rsTest.CursorLocation = adUseClient
        rsTest.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsTest.ActiveConnection = Nothing
        RWEB_Close
        If rsTest.State = adStateOpen Then
            If rsTest.Fields(0).Value > 0 Then
                sMsg = "You are unable to delete this record as it is referenced elsewhere in the system."
                MsgBox sMsg, vbInformation, "Delete"
                GoTo exit_sub
            End If
        End If
        
        'If not used anywhere delete it
        rsMinor.Delete
        DataChanged = True
        DoBatchUpdate
        MaxRow = MaxRow - 1
        DataGrid.Rebind
        If MaxRow < rpos And MaxRow > 0 Then
            rsMinor.MoveLast
            DataGrid.Bookmark = MakeBookmark(rsMinor.AbsolutePosition)
        Else
            DataGrid.ApproxCount = MaxRow
        End If
        
      End If
    End If

    
exit_sub:
    Set rsTest = Nothing
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
    Resume exit_sub
    
End Sub

Private Sub cboPrimaryCat_Click()
  
    If (cboPrimaryCat.ListIndex >= 0) Then
        
        mvarPrimaryId = PrimaryArr(cboPrimaryCat.ListIndex)
        
        'Reset the main category list in grid
        SetupMainCatCombo DataGrid.Columns(C_MAIN_CAT_NAME)
        
        SetupGridRecordSet
    
    End If

End Sub

Private Sub DataGrid_BeforeDelete(Cancel As Integer)
    Dim sMsg As String
    Dim sSQL As String
    Dim rsTest As ADODB.Recordset
    
    On Error GoTo err_handler
    
    'Assume cancel unless user can actually delete
    Cancel = True
    
    sMsg = "Confirm Delete of Minor Category - " & rsMinor.Fields("CatMinorName").Value & "?"
    If MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete") = vbYes Then

        'Make sure you can delete the record
        sSQL = "SELECT COUNT(*) FROM Linked_Docs " & _
               "WHERE CatMinorId = " & SqlChar(rsMinor.Fields("CatMinorId").Value)
        Set rsTest = New ADODB.Recordset
        RWEB_Open
        rsTest.CursorLocation = adUseClient
        rsTest.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsTest.ActiveConnection = Nothing
        RWEB_Close
        If rsTest.State = adStateOpen Then
            If rsTest.Fields(0).Value > 0 Then
                sMsg = "You are unable to delete this record as it is referenced elsewhere in the system."
                MsgBox sMsg, vbInformation, "Delete"
            Else
                'We can Delete!!!
                Cancel = False
            End If
        End If
    
    End If
    
exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DataGrid_BeforeDelete"
    Resume exit_sub
End Sub

Private Sub DataGrid_BeforeUpdate(Cancel As Integer)
    Dim i As Integer
    
    For i = 1 To 4
        If Len(Trim(DataGrid.Columns(i).Value)) = 0 Then
            MsgBox DataGrid.Columns(i).Caption & " must not be empty or blank.", vbOKOnly, "Input Error"
            Cancel = True
            Exit For
        End If
    Next i

End Sub

Private Sub Form_Initialize()
    MaxRow = 0
End Sub


Private Sub Form_Load()
 
    On Error GoTo err_handler
  
   FontFormControls Me
   
    Me.Height = Screen.Height * 0.75
    Me.Width = Screen.Width * 0.75
  
    With DataGrid
        .HeadLines = 1
        .HeadingStyle.BackColor = vb3DFace
        .HeadingStyle.Font.Bold = False

        .AllowColMove = False
        
        'Setup read-write security
        .AllowAddNew = bWriteOK
        .AllowDelete = False 'bWriteOK
        
        'Don't allow deletions at all
        btnDelete.Enabled = False 'bWriteOK
        btnDelete.Visible = False
        
        If bAllowDelete Then    'Override from command-line
            btnDelete.Enabled = True
            btnDelete.Visible = True
        End If
        
        .AllowUpdate = bWriteOK
    End With

exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume exit_sub

End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    
    If DataChanged = True Then
        If MsgBox("Changes have been made. Do you want to lose the changes?", vbQuestion + vbYesNo, "Lose Changes") = vbNo Then
            Cancel = True
            Exit Sub
        End If
    End If

End Sub


Private Sub Form_Resize()
Dim sWidth As Single
Dim lVar As Long
Dim sFirstColLeft As Single
    
    If Me.Height < 6000 Then Me.Height = 6000
    If Me.Width < 7500 Then Me.Width = 7500
    
    btnClose.Left = Me.ScaleWidth - btnClose.Width - (Screen.TwipsPerPixelX * 4)
    btnClose.Top = Me.ScaleHeight - btnClose.Height - (Screen.TwipsPerPixelY * 4)
    
    btnDelete.Move (Screen.TwipsPerPixelX * 4), btnClose.Top
    
    DataGrid.Move (Screen.TwipsPerPixelX * 4), _
      (Screen.TwipsPerPixelY * 6) + Picture1.Height, _
      Me.ScaleWidth - (Screen.TwipsPerPixelX * 8), _
      btnClose.Top - (Screen.TwipsPerPixelY * 12) - btnClose.Height
    
    
    For lVar = 0 To DataGrid.Columns.Count - 1
        If DataGrid.Columns(lVar).Visible = True Then
            sFirstColLeft = DataGrid.Columns(lVar).Left
            Exit For
        End If
    Next lVar
    
    sWidth = (DataGrid.Width - sFirstColLeft - DataGrid.VScrollWidth - (Screen.TwipsPerPixelX * 3)) / 100

End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    If Not (rsMinor Is Nothing) Then
        If rsMinor.State <> adStateClosed Then
            rsMinor.Close
        End If
        Set rsMinor = Nothing
    End If
    
    RWEB_Close

End Sub

Private Sub DataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    
    If (ColIndex = 1) Or (ColIndex = 2) Or (ColIndex = 3) Or (ColIndex = 4) Then
        If Len(Trim(DataGrid.Columns(ColIndex).Value)) = 0 Then
            MsgBox DataGrid.Columns(ColIndex).Caption & " must not be empty or blank.", vbOKOnly, "Input Error"
            Cancel = True
        End If
    End If
    
End Sub

Private Sub DataGrid_Error(ByVal DataError As Integer, Response As Integer)
    If DataError = 16389 Then
        Response = 0  'data error generated by cancel delete
    Else
        MsgBox "Error from True DBGrid: " & DataGrid.ErrorText
        Response = 0
    End If
End Sub

Private Sub DataGrid_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 17
            DataGrid.EditActive = True
        Case 27
            'Make sure if dropdown is escaped from that we can escape from row too.
            DataGrid.CurrentCellModified = False
            DataGrid.EditActive = False
    End Select
End Sub

Private Sub DataGrid_LostFocus()
    On Error Resume Next
    
    If DataGrid.DataChanged Then
        DataGrid.Update
        DataGrid.SetFocus
    End If
    
    On Error GoTo 0
End Sub

Private Sub DataGrid_SelChange(Cancel As Integer)
    DataGrid.SetFocus
End Sub

Private Sub DataGrid_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
  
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
            NewVal = DataGrid.Columns(i).DefaultValue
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
        rsMinor.Update
        
        DataChanged = True
        DoBatchUpdate

    End If
   
       
    'DataGrid.Enabled = False
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundAddData"
    Resume exit_sub

End Sub


Private Sub DataGrid_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null

End Sub


Private Sub DataGrid_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
  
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
    DataGrid.ApproxCount = MaxRow
     
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundReadDataEx"
    Resume exit_sub
  
End Sub


Private Sub DataGrid_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
  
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
        rsMinor.Update
        DataChanged = True
        DoBatchUpdate
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundWriteData"
    Resume exit_sub
    
End Sub


Private Sub SetupPrimaryCatCombo()
    Dim rsPrimary As ADODB.Recordset
    Dim sSQL As String

    On Error GoTo err_handler
 
    sSQL = "SELECT CatID,CatName " _
        & " FROM LU_Doc_Cat_Primary " _
        & " ORDER BY CatSeqNo"
        
    Set rsPrimary = New ADODB.Recordset
    RWEB_Open
    rsPrimary.CursorLocation = adUseClient
    rsPrimary.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsPrimary.ActiveConnection = Nothing
   RWEB_Close
    
    cboPrimaryCat.Clear
    
    'Reset Primary Array (holds guids against names)
    ReDim PrimaryArr(0)
    
    Do While Not rsPrimary.EOF
      If Not IsNull(rsPrimary.Fields("CatID").Value) Then
            cboPrimaryCat.AddItem rsPrimary.Fields("CatName").Value
            PrimaryArr(UBound(PrimaryArr)) = rsPrimary.Fields("CatId").Value
            ReDim Preserve PrimaryArr(UBound(PrimaryArr) + 1)
      End If
      
      rsPrimary.MoveNext
    Loop
    
    If cboPrimaryCat.ListCount > 0 Then
        cboPrimaryCat.ListIndex = 0
        mvarPrimaryId = PrimaryArr(cboPrimaryCat.ListIndex)
    End If


exit_sub:
    
    If Not (rsPrimary Is Nothing) Then
        Set rsPrimary = Nothing
    End If
    
   RWEB_Close
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupPrimaryCatCombo"
    Resume exit_sub
    
End Sub

Private Sub SetupMainCatCombo(This_dbgcol As TrueDBGrid80.Column)
    Dim rsMain As ADODB.Recordset
    Dim sSQL As String
    Dim viColumn As TrueDBGrid80.ValueItems
    Dim cItem As TrueDBGrid80.ValueItem
    
    On Error GoTo err_handler
 
    'Set up column
    With This_dbgcol
        Set viColumn = .ValueItems
        
        viColumn.Presentation = dbgComboBox
        viColumn.Translate = True
        viColumn.MaxComboItems = 10
        viColumn.Clear
        
        .DropDownList = True
    
    End With

   'First build Main Category list for lookup
    sSQL = "SELECT CatMainID,CatMainName " _
        & " FROM LU_Doc_Cat_Main " _
        & " WHERE CatID = " & SqlChar(mvarPrimaryId) _
        & " ORDER BY CatMainSeqNo"
        
    Set rsMain = New ADODB.Recordset
    RWEB_Open
    
    rsMain.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsMain.ActiveConnection = Nothing
   RWEB_Close
   
    If rsMain.State <> adStateClosed Then
        
        Do While Not rsMain.EOF
            
            If Not IsNull(rsMain.Fields(0).Value) Then
                Set cItem = New TrueDBGrid80.ValueItem
                cItem.Value = rsMain.Fields(0).Value
                If Not IsNull(rsMain.Fields(1).Value) Then
                    cItem.DisplayValue = rsMain.Fields(1).Value
                End If
                viColumn.Add cItem
            End If
            rsMain.MoveNext
        
        Loop
    
    End If

exit_sub:
    
    If Not (rsMain Is Nothing) Then
        Set rsMain = Nothing
    End If
    
   RWEB_Close
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupMainCatCombo"
    Resume exit_sub
    
End Sub
