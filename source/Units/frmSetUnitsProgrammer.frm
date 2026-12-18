VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmSetUnitsProgrammer 
   Caption         =   "Set Field Units"
   ClientHeight    =   6990
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   10890
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmSetUnitsProgrammer.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6990
   ScaleWidth      =   10890
   StartUpPosition =   2  'CenterScreen
   Begin TrueOleDBGrid60.TDBDropDown tddUnits 
      Height          =   2295
      Left            =   2040
      OleObjectBlob   =   "frmSetUnitsProgrammer.frx":0442
      TabIndex        =   8
      Top             =   1080
      Width           =   1605
   End
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   0
      ScaleHeight     =   330
      ScaleWidth      =   10830
      TabIndex        =   1
      Top             =   0
      Width           =   10890
      Begin VB.Timer Timer1 
         Interval        =   60000
         Left            =   7380
         Top             =   0
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "Close"
         Height          =   345
         Left            =   10230
         TabIndex        =   7
         Top             =   0
         Width           =   612
      End
      Begin VB.CommandButton cmdHelp 
         Height          =   345
         Left            =   9840
         Picture         =   "frmSetUnitsProgrammer.frx":1F73
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Help"
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   390
      End
      Begin VB.CommandButton cmdPreview 
         Height          =   345
         Left            =   9450
         Picture         =   "frmSetUnitsProgrammer.frx":2075
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Print Preview"
         Top             =   0
         UseMaskColor    =   -1  'True
         Width           =   390
      End
      Begin VB.ComboBox cboUnitType 
         Height          =   315
         Left            =   870
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   0
         Width           =   1935
      End
      Begin VB.TextBox txtUnitType 
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   288
         Left            =   120
         TabIndex        =   3
         Text            =   "Unit Type"
         Top             =   46
         Width           =   795
      End
      Begin VB.CheckBox chkShowInternalUnits 
         Caption         =   " Internal Units"
         Height          =   252
         Left            =   2970
         TabIndex        =   2
         Top             =   46
         Width           =   1692
      End
   End
   Begin TrueOleDBGrid60.TDBGrid tdbgUnits 
      Align           =   1  'Align Top
      Height          =   6555
      Left            =   0
      OleObjectBlob   =   "frmSetUnitsProgrammer.frx":25A7
      TabIndex        =   0
      Top             =   390
      Width           =   10890
   End
End
Attribute VB_Name = "frmSetUnitsProgrammer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const abs_start = 1
Dim rs_Units As ADODB.Recordset
Dim DataChanged As Boolean
Dim vitem As ValueItem
Dim rs_unit_conversion As ADODB.Recordset
Dim cn As ADODB.Connection
Dim MaxRow As Long
Dim MaxCol As Integer
Dim SaveWidth As Long
Dim bShowType As Boolean
Dim ThisUnitName(1 To 5) As Variant
Dim ThisField(1 To 5) As Variant
Dim ThisCategory As Long
Dim bProgrammer As Boolean



Private Sub SaveUnits()
  
  On Error Resume Next
  
  If DataChanged Then
    Screen.MousePointer = vbHourglass
    cn.Open
    Set rs_unit_conversion.ActiveConnection = cn
    rs_unit_conversion.Update
    rs_unit_conversion.UpdateBatch
    Set rs_unit_conversion.ActiveConnection = Nothing
    cn.Close
    DataChanged = False
    Screen.MousePointer = vbNormal
  End If
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SaveUnits"
  Resume exit_sub
  
End Sub
Private Sub SetRowCombos(ThisCategory As Long)
  Dim i As Long
  

  On Error GoTo err_handler
 
 
  rs_Units.Filter = "[Unit_Cat_Id]=" & ThisCategory
  Set tddUnits.DataSource = rs_Units
  
 
 
 
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SetRowCombos"
  Resume Next 'exit_sub
End Sub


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
              
        rs_unit_conversion.AbsolutePosition = Index
        vitem.DisplayValue = ""
        
        Select Case Col
          
            Case 0: getuserdata = rs_unit_conversion![TableName]
            Case 1: getuserdata = rs_unit_conversion![FieldName]
            
            Case 2
               If Not IsNull(rs_unit_conversion![InternalUnits_Id]) Then
                 rs_Units.Filter = "[LU_Id]=" & rs_unit_conversion![InternalUnits_Id]
                 If Not rs_Units.EOF Then
                   getuserdata = rs_Units!Unit_Name
                 Else
                   getuserdata = Null
                 End If
               Else
                getuserdata = Null
               End If
               
            Case 3
               If Not IsNull(rs_unit_conversion![MetricUnits_Id]) Then
                rs_Units.Filter = "[LU_Id]=" & rs_unit_conversion![MetricUnits_Id]
                If Not rs_Units.EOF Then
                  getuserdata = rs_Units!Unit_Name
                Else
                  getuserdata = Null
                End If
              Else
               getuserdata = Null
              End If
              
            Case 4
              If Not IsNull(rs_unit_conversion![ImperialUnits_Id]) Then
                rs_Units.Filter = "[LU_Id]=" & rs_unit_conversion![ImperialUnits_Id]
                If Not rs_Units.EOF Then
                  getuserdata = rs_Units!Unit_Name
                Else
                  getuserdata = Null
                End If
              Else
               getuserdata = Null
              End If
              
            Case 5
              If Not IsNull(rs_unit_conversion![API_Units_Id]) Then
                rs_Units.Filter = "[LU_Id]=" & rs_unit_conversion![API_Units_Id]
                If Not rs_Units.EOF Then
                  getuserdata = rs_Units!Unit_Name
                Else
                  getuserdata = Null
                End If
              Else
               getuserdata = Null
              End If
              
            Case 6
              If Not IsNull(rs_unit_conversion![CustomUnits_Id]) Then
                rs_Units.Filter = "[LU_Id]=" & rs_unit_conversion![CustomUnits_Id]
                If Not rs_Units.EOF Then
                  getuserdata = rs_Units!Unit_Name
                Else
                  getuserdata = Null
                End If
              Else
               getuserdata = Null
              End If
              
            Case 7: getuserdata = rs_unit_conversion![Unit_Cat_Id]
            Case 8: getuserdata = rs_unit_conversion![HasNoUnits]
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
       
       rs_unit_conversion.AbsolutePosition = Index
       
       
       Select Case Col
          Case 0: rs_unit_conversion![TableName] = Userval
          Case 1: rs_unit_conversion![FieldName] = Userval
          Case 2
            ThisUnitName(1) = Userval
            ThisField(1) = "InternalUnits_Id"
          Case 3
            ThisUnitName(2) = Userval
            ThisField(2) = "MetricUnits_Id"
          Case 4
            ThisUnitName(3) = Userval
            ThisField(3) = "ImperialUnits_Id"
          Case 5
            ThisUnitName(4) = Userval
            ThisField(4) = "API_Units_Id"
          Case 6
            ThisUnitName(5) = Userval
            ThisField(5) = "CustomUnits_Id"
          Case 7
            rs_unit_conversion![Unit_Cat_Id] = Userval
          Case 8: rs_unit_conversion![HasNoUnits] = Userval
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







Private Sub cmdClose_Click()
  
  If DataChanged Then
    cn.Open
    Set rs_unit_conversion.ActiveConnection = cn
    rs_unit_conversion.Update
    rs_unit_conversion.UpdateBatch
    Set rs_unit_conversion.ActiveConnection = Nothing
    cn.Close
  End If
  
  Unload Me
  
End Sub



Private Sub cmdPreview_Click()
  tdbgUnits.PrintInfo.PrintPreview
End Sub

Private Sub Form_Activate()

  Dim i As Long

  On Error GoTo err_handler
  
 'If frmSetCategoryUnits.bProgrammer Then Exit Sub

  If Not IsNull(frmSetCategoryUnits.cur_cat_id) Then
    For i = 0 To cboUnitType.ListCount
      If cboUnitType.ItemData(i) = frmSetCategoryUnits.cur_cat_id Then
        cboUnitType.ListIndex = i
        Exit For
      End If
    Next
  End If

  cboUnitType.SetFocus
  

exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Activate"
  Resume exit_sub
  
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
  rs_unit_conversion.Close
  Set rs_unit_conversion = Nothing
  rs_Units.Close
  Set rs_Units = Nothing
  
End Sub



Private Sub cboUnitType_Click()
  
  
  On Error GoTo err_handler
  
  SaveUnits
  
  
  
  
  With frmSetCategoryUnits
    If cboUnitType.ListIndex > 0 Then
      .rs_shape.AbsolutePosition = cboUnitType.ListIndex  '+ 1
      Set .rs_unit = .rs_shape.Fields("Units").Value
      ThisCategory = cboUnitType.ItemData(cboUnitType.ListIndex)
      rs_unit_conversion.Filter = "[Unit_Cat_Id]=" & ThisCategory
    Else
      rs_unit_conversion.Filter = ""
    End If
    MaxRow = rs_unit_conversion.RecordCount
    tdbgUnits.ReBind
    If MaxRow > 0 Then
      rs_unit_conversion.MoveFirst
      tdbgUnits.Bookmark = 1
      ThisCategory = rs_unit_conversion!Unit_Cat_Id
      SetRowCombos ThisCategory
    End If
    
    If Not .bProgrammer Then
      chkShowInternalUnits.Value = 0
      chkShowInternalUnits.Visible = False
    Else
      chkShowInternalUnits.Value = 1
      chkShowInternalUnits.Visible = True
    End If
    
    
    If cboUnitType.ListIndex > 0 Then
      tdbgUnits.Columns(7).Visible = False
      tdbgUnits.Columns(8).Visible = False
    Else
      tdbgUnits.Columns(7).Visible = True
      tdbgUnits.Columns(8).Visible = True
      tdbgUnits.Columns(7).Locked = Not bProgrammer
      tdbgUnits.Columns(8).Locked = Not bProgrammer
    End If
      
    
    
'    tdbgUnits.Columns(8).Visible = _
'      cboUnitType.ItemData(cboUnitType.ListIndex) = 0
'    tdbgUnits.Columns(7).Visible = _
'      cboUnitType.ItemData(cboUnitType.ListIndex) = 0
'    If tdbgUnits.Columns(7).Visible Then bShowType = True
    
  End With
   
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cboUnitType_Click"
  Resume exit_sub
    
  
End Sub

Private Sub chkShowInternalUnits_Click()
  Select Case chkShowInternalUnits
    Case 0
      tdbgUnits.Columns(2).Visible = False
    Case 1
      tdbgUnits.Columns(2).Visible = True
  End Select
End Sub


Private Sub Form_Load()

  Dim bm As Variant
  Dim ssql As String
  
  On Error GoTo err_handler

  

  Screen.MousePointer = vbHourglass
  
  bProgrammer = frmSetCategoryUnits.bProgrammer
  ThisCategory = -1
  Set vitem = New TrueOleDBGrid60.ValueItem
  
  
' units dropdown combo translation recordset
  ssql = "SELECT    LU_Id, Unit_Cat_Id, Unit_Name " _
    & "             From LU_Units " _
    & "   ORDER BY  Unit_Name"
  
  Set rs_Units = New ADODB.Recordset
  Set cn = frmSetCategoryUnits.cnn
  cn.Open
  rs_Units.Open ssql, cn, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_Units.Properties("Update Criteria") = adCriteriaKey
  Set rs_Units.ActiveConnection = Nothing
  cn.Close
  
  SaveWidth = Me.Width

  Set rs_unit_conversion = New ADODB.Recordset
  rs_unit_conversion.CursorLocation = adUseClient

  ssql = "SELECT TableName, FieldName, InternalUnits_Id, MetricUnits_Id, " _
    & "ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, " _
    & "HasNoUnits From tbl_Unit_Conversions ORDER BY TableName, FieldName"
    
  Set cn = frmSetCategoryUnits.cnn
  cn.Open
  rs_unit_conversion.Open ssql, cn, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_unit_conversion.Properties("Update Criteria") = adCriteriaKey
  Set rs_unit_conversion.ActiveConnection = Nothing
  cn.Close
  
  MaxCol = 9
'  MaxRow = rs_unit_conversion.RecordCount
'  tdbgUnits.ReBind
'  If MaxRow > 0 Then
'    rs_unit_conversion.MoveFirst
'    tdbgUnits.MoveFirst
'  End If
  
  With frmSetCategoryUnits
    tdbgUnits.Columns(2).Locked = Not bProgrammer
    cboUnitType.Clear
    .rs_shape.MoveFirst
    tdbgUnits.Columns(7).ValueItems.Clear
    tdbgUnits.Columns(7).ValueItems.Translate = True
    tdbgUnits.Columns(7).ValueItems.Presentation = _
      IIf(bProgrammer, dbgComboBox, dbgNormal)
    Set vitem = New TrueOleDBGrid60.ValueItem
    vitem.Value = 0
    vitem.DisplayValue = ""
    tdbgUnits.Columns(7).ValueItems.Add vitem
    cboUnitType.AddItem "<All>"
    cboUnitType.ItemData(cboUnitType.NewIndex) = 0
    
    Do While Not .rs_shape.EOF
      vitem.DisplayValue = .rs_shape![Unit_Cat_Name]
      vitem.Value = .rs_shape![Unit_Cat_Id]
      tdbgUnits.Columns(7).ValueItems.Add vitem
      cboUnitType.AddItem vitem.DisplayValue
      cboUnitType.ItemData(cboUnitType.NewIndex) = vitem.Value
      .rs_shape.MoveNext
    Loop
    
  End With

  tdbgUnits.AllowUpdate = True
  DataChanged = False
'  chkShowType_Click

  Screen.MousePointer = vbNormal

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
    
End Sub



Private Sub TDBGUnits_ComboSelect(ByVal ColIndex As Integer)
  If ColIndex = 7 Then tdbgUnits.Update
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

Private Sub tdbgUnits_KeyPress(KeyAscii As Integer)
 If KeyAscii = 17 Then
    tdbgUnits.EditActive = True
  End If
End Sub

Private Sub tdbgUnits_LostFocus()
  If tdbgUnits.DataChanged Then tdbgUnits.Update
End Sub


Private Sub TDBGUnits_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim ThisRow As Variant


On Error GoTo err_handler

  
  ThisRow = tdbgUnits.GetBookmark(0)
   If Not IsNull(ThisRow) Then
    rs_unit_conversion.AbsolutePosition = ThisRow
    ThisCategory = rs_unit_conversion!Unit_Cat_Id
    SetRowCombos ThisCategory
  End If
  
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgUnits_RowColChange"
    Resume exit_sub
End Sub

Private Sub TDBGUnits_SelChange(Cancel As Integer)
  tdbgUnits.SetFocus
End Sub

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
      For i = 1 To 5
        If Len(ThisUnitName(i)) > 0 And Len(ThisField(i)) > 0 Then
          rs_Units.Filter = "[Unit_Cat_Id]=" _
            & rs_unit_conversion![Unit_Cat_Id] _
            & " And [Unit_Name]='" & ThisUnitName(i) & "'"
            
          If rs_Units.RecordCount > 0 Then
            rs_unit_conversion.Fields(ThisField(i)) _
              = rs_Units!LU_Id
          End If
        End If
      Next
      
      rs_unit_conversion.Update
      DataChanged = True
      
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgUnits_UnboundWriteData"
    Resume exit_sub
  
End Sub

Private Sub Timer1_Timer()
  
  SaveUnits
  
End Sub
