VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmWLPressureGradient 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Pressure Gradients"
   ClientHeight    =   4965
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7980
   ControlBox      =   0   'False
   Icon            =   "frmWLPressureGradient.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4965
   ScaleWidth      =   7980
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   6450
      TabIndex        =   2
      Top             =   4500
      Width           =   1095
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   420
      TabIndex        =   1
      Top             =   4500
      Width           =   1095
   End
   Begin TrueDBGrid80.TDBGrid dbgGradient 
      Bindings        =   "frmWLPressureGradient.frx":000C
      Height          =   4245
      Left            =   90
      OleObjectBlob   =   "frmWLPressureGradient.frx":001C
      TabIndex        =   0
      Top             =   120
      Width           =   7785
   End
End
Attribute VB_Name = "frmWLPressureGradient"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public dDate As Date
Private rsGrad As ADODB.Recordset
'Private db As DAO.Database
Private sNAmes As Variant
Private DataChanged As Boolean
'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.field


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim Index As Long, savebm As Variant
Dim fName As String
Dim X As Variant

    On Error GoTo err_handler
        
'   Figure out which recordset row the bookmark refers to
    Index = IndexFromBookmark(Bookmark, 0)
    
    If Index < abs_Start Or Index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        
        On Error Resume Next
        savebm = rsGrad.Bookmark
        On Error GoTo err_handler
        
        rsGrad.AbsolutePosition = Index
        fName = sNAmes(Col)
        
        Select Case Col
          Case 0
            GetUserData = rsGrad.Fields(fName)
          Case 1, 2, 3, 4
            Set fld = rsGrad.Fields(fName)
            X = cu.getX(stbl, fld.Name, fld.Value)
            GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
          Case 5
            Set fld = rsGrad.Fields(fName)
            X = cu.getX(stbl, fld.Name, fld.Value)
            GetUserData = IIf(IsNull(X), Null, Format(X, "0.000"))
          Case Else
            GetUserData = rsGrad.Fields(fName)
        End Select
        
    End If
    
    On Error Resume Next
    rsGrad.Bookmark = savebm
    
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


Private Sub SendCaptionInfo()
  Dim sCap As String
    
  On Error GoTo err_handler
    
' Send the current caption information to the Add/Edit screen
'
' Top_Depth
  Set fld = rsGrad.Fields("Top_Depth")
  sCap = frmShowsAE.lblTopDepth.Caption
  frmShowsAE.lblTopDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
    & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Bottom_Depth
  Set fld = rsGrad.Fields("Bottom_Depth")
  sCap = frmShowsAE.lblBottomDepth.Caption
  frmShowsAE.lblBottomDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
    & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
        
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendCaptionInfo"
  Resume Next 'exit_sub
  
End Sub


Private Sub HandleEmptyGrid()
On Error GoTo err_handler

    ' Handles the "empty grid = show add/edit form"
     ' Force an addnew if no records present
    
    Dim i As Integer
        ' Only called if the form is on the screen(ie. not if called in initialisation)
    If (rsGrad.RecordCount = 0) And _
            (frmWLPressureGradient.Visible = True) Then
      'If bWriteOK Then
      '  If (MsgBox("There are no Show intervals. Add one?", vbYesNo, "No intervals") = vbYes) Then
      '  '   btnAdd.SetFocus
      '     SendKeys "~"
      '  Else
      '     btnOK.SetFocus
      '     SendKeys "~"
      '  End If
      'Else
        MsgBox "There are no Pressure Gradients.", vbOKOnly
        btnOK_Click
      'End If
    End If
   
exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
   Resume exit_sub
      
End Sub

Private Sub btnAdd_Click()
On Error GoTo err_handler

  Dim lNewSeq As Long
  Dim i As Integer
  Dim rsDummy As ADODB.Recordset
  Dim sSQL As String
  Dim lCurrentReport As String
  Dim savemaxrow As Long
  Dim savemaxcol As Integer
  Dim X As Variant
    
  ShowStatus ("Adding new Show interval...")
  lCurrentReport = frmMorning.lCurrentReport

' Create a new interval
  If rsGrad.RecordCount = 0 Then
    lNewSeq = 1
  Else
' Get the next sequence number
    rsGrad.Sort = "Seq ASC"
    rsGrad.MoveLast
    lNewSeq = rsGrad.Fields("Seq").Value + 1
    rsGrad.Sort = "Top_Depth ASC"
  End If

' Let the edit screen edit this new interval
    savemaxrow = MaxRow
    savemaxcol = MaxCol
    Load frmShowsAE
   
    If Not (rsGrad.RecordCount = 0) Then
      frmShowsAE.txtTopDepth.Text = rsGrad.Fields("Bottom_Depth").Value
    Else
    ' Check for last interval of previous morning report
      sSQL = "SELECT MAX(MR_Shows_Table.Bottom_Depth) AS MaxDepth " _
        & "FROM (MR_Shows_Table INNER JOIN Morning_Report_Table ON " _
        & "MR_Shows_Table.MRAuto = Morning_Report_Table.MRAuto) " _
        & "WHERE Morning_Report_Table.HoleID = " & SqlChar(HoleId)
        
   '  Set rsDummy = db.OpenRecordset(sSQL, dbOpenDynaset)
   '  On Error Resume Next
   '  rsDummy.MoveLast
   '  On Error GoTo err_handler
      
      Set rsDummy = New ADODB.Recordset
      rsDummy.CursorLocation = adUseClient
      RWEB_Open
      rsDummy.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsDummy.ActiveConnection = Nothing
      RWEB_Close
      If Not rsDummy.EOF Then
        frmShowsAE.txtTopDepth.Text = IIf(IsNull(rsDummy!MaxDepth), "", rsDummy!MaxDepth)
      Else
        frmShowsAE.txtTopDepth.Text = ""
      End If
      rsDummy.Close
      Set rsDummy = Nothing
    End If
    
  ' Clear text boxes
    frmShowsAE.txtMRDate.Text = Format(dDate, "dd-Mmm-yyyy")
    frmShowsAE.txtTopDepth.Text = ""
    frmShowsAE.txtBottomDepth.Text = ""
    frmShowsAE.txtPercentRange.Text = ""
    frmShowsAE.txtShow.Text = ""
    frmShowsAE.InitialiseAdd
    
'   set units labels
    SendCaptionInfo
    
    ShowStatus ("")
    frmShowsAE.Show vbModal
    
    ' if OK, save the new interval
    If frmShowsAE.Retval = ok Then
        With rsGrad
            .AddNew
            .Fields("MRSAuto").Value = CreateGUID
            .Fields("MRAuto").Value = lCurrentReport
            .Fields("Report_Date").Value = dDate
            .Fields("Seq").Value = lNewSeq
            
        '   convert UOM
            Set fld = .Fields("Top_Depth")
            X = frmShowsAE.txtTopDepth.Text
            .Fields("Top_Depth").Value = cu.storeY(stbl, fld.Name, X)
              
            Set fld = .Fields("Bottom_Depth")
            X = frmShowsAE.txtBottomDepth.Text
            .Fields("Bottom_Depth").Value = cu.storeY(stbl, fld.Name, X)
               
            .Fields("Percent_Range").Value = IIf(Len(frmShowsAE.txtPercentRange.Text) > 0, _
               frmShowsAE.txtPercentRange.Text, Null)
            .Fields("Shows").Value = IIf(Len(frmShowsAE.txtShow.Text) > 0, _
               frmShowsAE.txtShow.Text, Null)
           
            .Update
            DataChanged = True
            DoBatchUpdate
            
        End With
        
        MaxRow = rsGrad.RecordCount
        MaxCol = savemaxcol
        dbgGradient.Rebind
     '  rs_Shows.Bookmark = rs_Shows.LastModified
        If MaxRow > 0 Then
          rsGrad.MoveLast
          dbgGradient.Bookmark = MakeBookmark(rsGrad.AbsolutePosition)
        End If
        
'        btnEdit.Enabled = bWriteOK And rsGrad.RecordCount > 0
        btnDelete.Enabled = bWriteOK And rsGrad.RecordCount > 0
        
    End If
    
    Unload frmShowsAE
   
exit_sub:
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnAdd_Click"
   Resume Next 'exit_sub
          
End Sub
Private Sub btnDelete_Click()
    Dim sMsg As String
    Dim i As Integer
    Dim rpos As Long
  
    If (rsGrad.RecordCount > 0) Then
      sMsg = "Delete this Pressure Gradient?"
      If (MsgBox(sMsg, vbOKCancel, "Gradient Delete") = vbOK) Then
      ' Delete the interval
        rpos = rsGrad.AbsolutePosition
        rsGrad.Delete
        DataChanged = True
        DoBatchUpdate
        MaxRow = rsGrad.RecordCount
        dbgGradient.Rebind
        If MaxRow > 0 Then
          If MaxRow < rpos Then
            rsGrad.MoveLast
            dbgGradient.Bookmark = MakeBookmark(rsGrad.AbsolutePosition)
          Else
            dbgGradient.ApproxCount = MaxRow
          End If
        End If
'        btnEdit.Enabled = bWriteOK And rsGrad.RecordCount > 0
        btnDelete.Enabled = bWriteOK And rsGrad.RecordCount > 0
        HandleEmptyGrid
      End If
    End If
    
   
exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
   Resume exit_sub
              
End Sub
Private Sub btnEdit_Click()
On Error GoTo err_handler

   'Dim lNewSeq As Long
    Dim i As Integer
    Dim savemaxrow As Long
    Dim savemaxcol As Integer
    Dim bm As Variant
    Dim X As Variant
    
    savemaxrow = MaxRow
    savemaxcol = MaxCol
    
    ShowStatus ("Loading interval...")
    Load frmShowsAE
        
  ' Send the current interval info
    With frmShowsAE
      .txtMRDate.Text = IIf(IsNull(rsGrad.Fields("Report_Date").Value), _
        "", Format(rsGrad.Fields("Report_Date").Value, "dd-Mmm-yyyy"))
        
    ' convert depths into output display units
      Set fld = rsGrad.Fields("Top_Depth")
      X = cu.getX(stbl, fld.Name, fld.Value)
      .txtTopDepth = Format(X, "0.00")
      
      Set fld = rsGrad.Fields("Bottom_Depth")
      X = cu.getX(stbl, fld.Name, fld.Value)
      .txtBottomDepth = Format(X, "0.00")
       
      .txtPercentRange.Text = Field2Text(rsGrad.Fields("Percent_Range").Value)
      .txtShow.Text = Field2Text(rsGrad.Fields("Shows").Value)
      .InitialiseEdit
    End With
    
    SendCaptionInfo
    
    
    ShowStatus ("")
    frmShowsAE.Show vbModal
    MaxRow = savemaxrow
    MaxCol = savemaxcol
    
    If frmShowsAE.Retval = ok Then
       'rs_Shows.Edit
      ' Receive the current interval info, already validated
        With rsGrad
            
        '   convert UOM
            If frmShowsAE.txtTopDepth.DataChanged Then
                Set fld = .Fields("Top_Depth")
                X = frmShowsAE.txtTopDepth.Text
                .Fields("Top_Depth").Value = cu.storeY(stbl, fld.Name, X)
                DataChanged = True
            End If
            If frmShowsAE.txtBottomDepth.DataChanged Then
                Set fld = .Fields("Bottom_Depth")
                X = frmShowsAE.txtBottomDepth.Text
                .Fields("Bottom_Depth").Value = cu.storeY(stbl, fld.Name, X)
                DataChanged = True
            End If
            If frmShowsAE.txtPercentRange.DataChanged Then
                .Fields("Percent_Range").Value = frmShowsAE.txtPercentRange.Text
                DataChanged = True
            End If
            If frmShowsAE.txtShow.DataChanged Then
                .Fields("Shows").Value = frmShowsAE.txtShow.Text
                DataChanged = True
            End If
        End With
        
        If DataChanged Then
          rsGrad.Update
          DoBatchUpdate
          bm = rsGrad.Bookmark
          dbgGradient.Rebind
          If MaxRow > 0 Then
            rsGrad.Bookmark = bm
            dbgGradient.Bookmark = MakeBookmark(rsGrad.AbsolutePosition)
          End If
        End If
    End If
    
    Unload frmShowsAE

exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnEdit_Click"
   Resume exit_sub
      

End Sub
Private Sub btnOK_Click()
  DoBatchUpdate
  Unload Me
End Sub
Private Sub dbgGradient_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo err_handler
  
  Dim rpos As Long
      
  rpos = IndexFromBookmark(dbgGradient.GetBookmark(0), 0)
    
  If rpos >= abs_Start Then _
    rsGrad.AbsolutePosition = rpos


exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgGradient_RowColChange"
   Resume exit_sub
  
End Sub

Private Sub dbgGradient_SelChange(Cancel As Integer)
On Error GoTo err_handler
  
  Dim rpos As Long
      
  rpos = IndexFromBookmark(dbgGradient.GetBookmark(0), 0)
    
  If rpos >= abs_Start Then _
    rsGrad.AbsolutePosition = rpos


exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgGradient_SelChange"
   Resume exit_sub
  
End Sub

Private Sub dbgGradient_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    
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
       dbgGradient.ApproxCount = MaxRow
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgGradient_UnboundReadDataEx"
    Resume exit_sub
  
End Sub

Private Sub Form_Activate()
Static bBeenHere As Boolean

    If Not bBeenHere Then
        bBeenHere = True
        HandleEmptyGrid
    End If
End Sub


Private Sub Form_Load()
On Error GoTo err_handler
  
  Dim i As Integer
  Dim sSQL As String
  Dim sCap As String
    
  FontFormControls Me
  
' set units conversion object
  Set cu = New PDSIUOM.UOM
  cu.ConnectionString = cnRweb.ConnectionString
  cu.Load cu.ConnectionString, Cur_DisplayUnit
  
  stbl = "Wireline_Pressure_Gradient_Table"


  
'  lCurrentReport = frmMorning.lCurrentReport
  DataChanged = False

' Datasource Initialisation
    sSQL = "SELECT WPGAuto, DepthStart,DepthEnd,PressureStart,PressureEnd,Gradient "
    sSQL = sSQL & " FROM Wireline_Pressure_Gradient_Table "
    sSQL = sSQL & " WHERE WRAuto = " & SqlChar(frmWLPressureData.sRunSeq)
    '& "ORDER BY MR_Shows_Table.Top_Depth"
    
  'Set db = OpenDatabase(sdbpathname)
  'Set rs_Shows = db.OpenRecordset(sSQL, dbOpenDynaset)
  
  sNAmes = Array("WPGAuto", "DepthStart", "DepthEnd", "PressureStart", "PressureEnd", "Gradient")
    
  'On Error Resume Next
  'rs_Shows.MoveLast
  'On Error GoTo err_handler
     
  Set rsGrad = New ADODB.Recordset
  rsGrad.CursorLocation = adUseClient
  RWEB_Open
  rsGrad.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rsGrad.Properties("Update Criteria") = adCriteriaKey
  Set rsGrad.ActiveConnection = Nothing
  'rs_Shows("Seq").Properties("Optimize") = True
  'rs_Shows("Top_Depth").Properties("Optimize") = True
  
  RWEB_Close
     
' setup grid
'
' set units labels on grid-column headings
'
' Top_Depth
  Set fld = rsGrad.Fields("DepthStart")
  sCap = dbgGradient.Columns(1).Caption
  dbgGradient.Columns(1).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Bottom_Depth
  Set fld = rsGrad.Fields("DepthEnd")
  sCap = dbgGradient.Columns(2).Caption
  dbgGradient.Columns(2).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)

  'PressureStart
  Set fld = rsGrad.Fields("PressureStart")
  sCap = dbgGradient.Columns(3).Caption
  dbgGradient.Columns(3).Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  
  'PressureEnd
  Set fld = rsGrad.Fields("PressureEnd")
  sCap = dbgGradient.Columns(4).Caption
  dbgGradient.Columns(4).Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  
  'PressureStart
  Set fld = rsGrad.Fields("Gradient")
  sCap = dbgGradient.Columns(5).Caption
  dbgGradient.Columns(5).Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  
  MaxCol = 6
  MaxRow = rsGrad.RecordCount
  dbgGradient.Rebind
  If MaxRow > 0 Then
    rsGrad.MoveLast
    dbgGradient.Bookmark = MakeBookmark(rsGrad.AbsolutePosition)
  End If
  
'  btnAdd.Enabled = bWriteOK
  btnDelete.Enabled = bWriteOK And MaxRow > 0
  
  'xCentre Me
      
exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
   Resume exit_sub
Resume
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next

If Not rsGrad Is Nothing Then
  rsGrad.Close
  Set rsGrad = Nothing
End If

'db.Close
'Set db = Nothing

End Sub


Private Sub DoBatchUpdate()

  On Error GoTo err_handler
  
  If DataChanged Then
    RWEB_Open
    Set rsGrad.ActiveConnection = cnRweb
    rsGrad.UpdateBatch
    Set rsGrad.ActiveConnection = Nothing
    RWEB_Close
    DataChanged = False
  End If
  
exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
  Resume exit_sub
  
End Sub




