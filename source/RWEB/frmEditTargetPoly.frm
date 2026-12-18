VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmEditTargetPoly 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Target Polygon"
   ClientHeight    =   4065
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3315
   HelpContextID   =   47
   Icon            =   "frmEditTargetPoly.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4065
   ScaleWidth      =   3315
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   WhatsThisHelp   =   -1  'True
   Begin TrueDBGrid80.TDBGrid tdbgPoly 
      Height          =   2655
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   3135
      _ExtentX        =   5530
      _ExtentY        =   4683
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Polygon X"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Polygon Y"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   2
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=2"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2302"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2223"
      Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=512"
      Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(6)=   "Column(1).Width=2302"
      Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=2223"
      Splits(0)._ColumnProps(9)=   "Column(1)._ColStyle=512"
      Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowDelete     =   -1  'True
      AllowAddNew     =   -1  'True
      DataMode        =   2
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   -2147483633
      RowDividerColor =   13160660
      RowSubDividerColor=   13160660
      DirectionAfterEnter=   1
      DirectionAfterTab=   1
      MaxRows         =   250000
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&HFFFFC0&"
      _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
      _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(16)  =   "RecordSelectorStyle:id=53,.parent=2,.namedParent=55"
      _StyleDefs(17)  =   "FilterBarStyle:id=56,.parent=1,.namedParent=58"
      _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
      _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
      _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
      _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
      _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
      _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
      _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
      _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
      _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
      _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=54,.parent=53"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=57,.parent=56"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=40,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=37,.parent=12,.alignment=2"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=38,.parent=13,.alignment=3"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=39,.parent=15"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=44,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=41,.parent=12,.alignment=2"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=42,.parent=13,.alignment=3"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=43,.parent=15"
      _StyleDefs(38)  =   "Named:id=29:Normal"
      _StyleDefs(39)  =   ":id=29,.parent=0"
      _StyleDefs(40)  =   "Named:id=30:Heading"
      _StyleDefs(41)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(42)  =   ":id=30,.wraptext=-1"
      _StyleDefs(43)  =   "Named:id=31:Footing"
      _StyleDefs(44)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(45)  =   "Named:id=32:Selected"
      _StyleDefs(46)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(47)  =   "Named:id=33:Caption"
      _StyleDefs(48)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(49)  =   "Named:id=34:HighlightRow"
      _StyleDefs(50)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(51)  =   "Named:id=35:EvenRow"
      _StyleDefs(52)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(53)  =   "Named:id=36:OddRow"
      _StyleDefs(54)  =   ":id=36,.parent=29"
      _StyleDefs(55)  =   "Named:id=55:RecordSelector"
      _StyleDefs(56)  =   ":id=55,.parent=30"
      _StyleDefs(57)  =   "Named:id=58:FilterBar"
      _StyleDefs(58)  =   ":id=58,.parent=29"
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   3600
      Width           =   975
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2250
      TabIndex        =   3
      Top             =   3600
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Enter the X and Y coordinates defining the vertices of the target polygon."
      Height          =   495
      Left            =   120
      TabIndex        =   1
      Top             =   2880
      Width           =   3135
   End
End
Attribute VB_Name = "frmEditTargetPoly"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 47
Option Explicit


Public DataChanged As Boolean
Private sForeignKey As String

Dim rs_Poly As ADODB.Recordset
#If False Then
   Dim sSQL
   Dim Value
   Dim DefaultValue
   Dim ReBind
   Dim Value
#End If

            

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
      
    rs_Poly.AbsolutePosition = index
    
    rs_Poly.Delete
    
    DeleteRow = True
    DataChanged = True
    DoBatchUpdate
    
  
    'Calibrate scroll bars based on new dataset size
    tdbgPoly.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DeleteRow"
    Resume exit_function

End Function


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long
    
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
                
        rs_Poly.AbsolutePosition = index
     
        Select Case Col
            Case 0: GetUserData = rs_Poly![Polygon_X]
            Case 1: GetUserData = rs_Poly![Polygon_Y]
            Case Else
                'this should not have happened!
        End Select
       
        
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

    Dim newPKey As String

    On Error GoTo err_handler

    'Since the grid row index of the last record is
    '(MaxRow), the next available index for the row
    'to be added is (MaxRow+1), so create a bookmark for
    'the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_Start)
    
    'Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
  
    'Add a new row to the dataset
    
    rs_Poly.AddNew
 
    On Error Resume Next  'next statement sometimes fires a spurious FieldChangeCompleteError

retry:
    newPKey = CreateGUID
    rs_Poly![PolygonID] = newPKey
    If Err.Number = -2147217887 Then
        'in FieldChangeCompleteError event adStatus argument is set to
        'adStatusErrorsOcurred, yet pError object is not set!
        'try again with a new guid
        Err.Clear
        GoTo retry
    End If
    
    On Error GoTo err_handler
    rs_Poly![WTAuto] = sForeignKey
    
    
    
    '
    'Calibrate the scroll bars based on the new dataset
    'size.
    tdbgPoly.ApproxCount = MaxRow
    
exit_function:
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
    
    On Error GoTo err_handler
    
    'Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null
        ' to indicate failure
        StoreUserData = False
    Else
       
       rs_Poly.AbsolutePosition = index
  '    rs_Poly.Edit
       DataChanged = True
       Select Case Col
            Case 0: rs_Poly![Polygon_X] = Userval
            Case 1: rs_Poly![Polygon_Y] = Userval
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
  DataChanged = False
  Unload Me
  'YFC 20251219 === Hide di ganti jadi Unload Agar Load Selalu refresh
  'Hide
End Sub

Private Sub cmdOK_Click()

  If tdbgPoly.DataChanged Then tdbgPoly.Update
  If DataChanged Then
    If rs_Poly.RecordCount > 0 And rs_Poly.RecordCount < 3 Then
      MsgBox "Invalid polygon.  Must be a minimum of 3 points.", vbOKOnly
      tdbgPoly.SetFocus
      Exit Sub
    End If
  End If
  
  Unload Me
  
End Sub





Private Sub Form_Load()

  Dim sSQL As String
   
  On Error GoTo err_handler
  
   FontFormControls Me
    

  sForeignKey = frmTargetAddEdit.sWTAuto
  
    
'  sSql = "SELECT PolygonID, WTAuto, Polygon_X, Polygon_Y " _
'    & "From Well_Target_Polygons WHERE WTAuto = " & SqlChar(sForeignKey) _
'    & " ORDER BY PolygonID"

  'YFC 20260209 Update Order Nya DateCreate Asc ======
  sSQL = "SELECT PolygonID, WTAuto, Polygon_X, Polygon_Y " _
    & "From Well_Target_Polygons WHERE WTAuto = " & SqlChar(sForeignKey) _
    & " ORDER BY DateCreate Asc"
    
  Set rs_Poly = New ADODB.Recordset
  rs_Poly.CursorLocation = adUseClient
  RWEB_Open
  rs_Poly.open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  Set rs_Poly.ActiveConnection = Nothing
  RWEB_Close
 
  rs_Poly.Properties("Update Criteria") = adCriteriaKey
   
  MaxCol = 2
  MaxRow = rs_Poly.RecordCount
  tdbgPoly.Caption = frmTargetAddEdit.sTarget_Name
  tdbgPoly.ReBind
  If MaxRow > 0 Then
    rs_Poly.MoveLast
    tdbgPoly.Bookmark = MakeBookmark(rs_Poly.AbsolutePosition)
  End If
 
  DataChanged = False
  
   
exit_sub:
   RWEB_Close

   'Set security
   LockFormControls Me
   cmdCancel.Enabled = True
  
   Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
   
End Sub







Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

'   block user-cancel
    If (UnloadMode = vbFormControlMenu) Then
     Cancel = vbCancel
     Unload Me
     'Hide
    End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  rs_Poly.Close
  Set rs_Poly = Nothing
End Sub
Private Sub DoBatchUpdate()
  On Error GoTo err_handler
  
  If DataChanged Then
      RWEB_Open
      Set rs_Poly.ActiveConnection = cnRweb
      rs_Poly.UpdateBatch
      Set rs_Poly.ActiveConnection = Nothing
      RWEB_Close
  End If
  
exit_sub:
  RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".doBatchUpdate"
  Resume exit_sub
  
End Sub
Private Sub tdbgPoly_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
 
    Select Case ColIndex
        Case 0, 1
            If Len(Trim(tdbgPoly.Columns(ColIndex))) = 0 Then
                MsgBox "This field must not be empty or blank", vbOKOnly, "Input Error"
                Cancel = True
            ElseIf Not IsNumeric(tdbgPoly.Columns(ColIndex)) Then
                MsgBox "This field must be numeric.", vbOKOnly, "Input Error"
                Cancel = True
            End If
        Case Else
        '
    End Select
End Sub

Private Sub tdbgPoly_BeforeDelete(Cancel As Integer)
Dim sMsg As String

    sMsg = "Confirm Delete " & "?"
    If MsgBox(sMsg, vbQuestion + vbOKCancel, "Confirm Delete?") = vbCancel Then
        Cancel = -1
        Exit Sub
    End If
    
End Sub

Private Sub tdbgPoly_Error(ByVal DataError As Integer, Response As Integer)
    Dim lError As Long
    
    If DataError = 16389 Then
        Response = 0  'data error generated by cancel delete
    Else
        lError = DataError
        LogError lError, tdbgPoly.ErrorText, Me.Name & ".tdbgPoly_Error (TrueDBGrid)"
        Response = 0
    End If
End Sub

Private Sub tdbgPoly_KeyPress(KeyAscii As Integer)
    If KeyAscii = 17 Then
        tdbgPoly.EditActive = True
    End If
End Sub

Private Sub tdbgPoly_LostFocus()
  If tdbgPoly.DataChanged Then tdbgPoly.Update
End Sub

Private Sub tdbgPoly_SelChange(Cancel As Integer)
  tdbgPoly.SetFocus
End Sub

Private Sub tdbgPoly_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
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
            NewVal = tdbgPoly.Columns(i).DefaultValue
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
        rs_Poly.Update
        DataChanged = True
        DoBatchUpdate
    End If
   
   
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgPoly_UnboundAddData"
    Resume exit_sub
End Sub

Private Sub tdbgPoly_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null
    
End Sub

Private Sub tdbgPoly_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
    tdbgPoly.ApproxCount = MaxRow
     
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgPoly_UnboundReadDataEx"
    Resume exit_sub
  
End Sub

Private Sub tdbgPoly_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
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
        rs_Poly.Update
        DataChanged = True
        DoBatchUpdate
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgPoly_UnboundWriteData"
    Resume exit_sub
End Sub





