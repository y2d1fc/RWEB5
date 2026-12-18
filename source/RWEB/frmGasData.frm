VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmGasData 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Gas Data"
   ClientHeight    =   7620
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   11985
   Icon            =   "frmGasData.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7620
   ScaleWidth      =   11985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   10650
      TabIndex        =   1
      Top             =   6990
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   10650
      TabIndex        =   0
      Top             =   6510
      Width           =   1215
   End
   Begin TrueDBGrid80.TDBGrid dbgCuttings 
      Height          =   7275
      Left            =   90
      OleObjectBlob   =   "frmGasData.frx":000C
      TabIndex        =   2
      Top             =   90
      Width           =   10365
   End
End
Attribute VB_Name = "frmGasData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Retval As Integer

Dim rsGasData As ADODB.Recordset
Dim cu As PDSIUOM.UOM
Dim stbl As String
Dim fld As ADODB.field

Public Sub Initialise() 'bEdit As Boolean, bShows As Boolean, Optional RecordId As String = "")
    ' bEdit = TRUE ;    Allow cuttings/liths to be edited
    ' bEdit = FALSE;    Don't allow cuttings/liths to be edited
    '                   (when adding to reports, for instance)
    ' bShows = TRUE if being called by the ShowsAE form.

'Dim sSQL As String
'Dim iWidth As Integer
Dim i As Integer
Dim icount As Integer
Dim sMsg As String
Dim X As Long
Dim cItem As TrueDBGrid80.ValueItem
Dim sFilter As String
Dim vDepth As Variant
Dim sTopDepth As Single, sBottomDepth As Single

    On Error GoTo err_handler
        
 '  initialise tdbgrid settings
    MaxRow = 0
    MaxCol = 8
    Retval = vbOK
    
  ' Set Cuttings Frame properties
'    frameCuttings.Caption = "Cuttings Lithology"
    
'            frameCuttings.ForeColor = &HFF&
            
            'vDepth = cu.storeY("Cuttings_Description_Header_Table", _
              "Interval_Top_Depth", frmGasAE.txtGas(0).Text)
            sTopDepth = Format(frmGasAE.txtGas(0).Text, "0.00") 'vDepth, "0.00")
          
            'vDepth = cu.storeY("Cuttings_Description_Header_Table", _
              "Interval_Bottom_Depth", frmGasAE.txtGas(1).Text)
            sBottomDepth = Format(frmGasAE.txtGas(1).Text, "0.00")  'vDepth, "0.00")
            
           'sSql = "SELECT Cuttings_Description_Header_Table.* " _
           '         & " From Cuttings_Description_Header_Table" _
           '         & " WHERE (((Cuttings_Description_Header_Table.[Well Sequence])= " & WellID & ") AND " _
           '         & " ((Cuttings_Description_Header_Table.Interval_Top_Depth)>= " & sTopDepth & ") AND " _
           '         & " ((Cuttings_Description_Header_Table.Interval_Bottom_Depth)<= " & sBottomDepth & "))" _
           '         & " ORDER BY Cuttings_Description_Header_Table.Interval_Top_Depth," _
           '         & " Cuttings_Description_Header_Table.Interval_Bottom_Depth"
           'sOldSql = sSql
           'Set rs_Cuttings = db.OpenRecordset(sSql, dbOpenDynaset)
           'On Error Resume Next
           'rs_Cuttings.MoveLast
            sFilter = "LagDepthMD >= " & sTopDepth _
              & " AND LagDepthMD <= " & sBottomDepth
              
            rsGasData.Filter = sFilter
            
            
           'On Error GoTo err_handler
            If rsGasData.RecordCount = 0 Then
                sMsg = MsgBox("No records between " & frmGasAE.txtGas(0).Text & _
                        " and " & frmGasAE.txtGas(1).Text & vbCrLf _
                        & " Use All Records and continue? ", vbInformation + vbYesNo, "No Data")
                If sMsg = vbYes Then
                   ' sSql = "SELECT * FROM Cuttings_Description_Header_Table " _
                   '         & "WHERE [Well Sequence]=" & Str$(WellID) _
                   '         & " ORDER BY Interval_Top_Depth"
                   ' Set rs_Cuttings = db.OpenRecordset(sSql, dbOpenDynaset)
                   rsGasData.Filter = ""
                Else
                    Retval = vbCancel
                    Exit Sub
                End If
            End If
          ' Debug.Print sSQL
            X = rsGasData.RecordCount
            
        
    MaxRow = rsGasData.RecordCount
    MaxCol = 13
    dbgCuttings.Rebind
'    If MaxRow > 0 Then
'        If RecordId <> "" Then
'            rsGasData.MoveFirst
'            rsGasData.Find "CDAuto = " & sqlchar(RecordId) , , adSearchForward
'            If rsGasData.EOF Then rsGasData.MoveLast
'        Else
'            rsGasData.MoveLast
'        End If
'    End If
    
    If rsGasData.RecordCount = 0 Then 'And bShows Then
        i = MsgBox("No Data for Selected Interval.", vbOKOnly + vbInformation, "No Data")
        Exit Sub
    End If
    
    If (rsGasData.RecordCount = 0) Then
        'bFirstTime = True
    Else
        ' Move to deepest cutting
        ' rs_Cuttings.MoveLast
        icount = rsGasData.RecordCount
        'If bEdit Or bShows Then
        '    frameCuttings.Caption = "Cuttings Lithology - " & icount & " Record(s)"
        'Else
        '    frameCuttings.Caption = "Filtered Cuttings Lithology - " & icount & " Record(s)"
        'End If
      ' HighLightCurrentGridRow
    End If
    'SetupCuttingsButtons
    
    'tabLithology.Tabs = 6
    
   ' dbgCuttings.Rebind
   ' dbgCuttings.Refresh
    
    ' Setup all lithology tabs
    
  ' Initialise Booleans
'    bAllowEditing = bEdit
'    bEditTab = False
'    bLithologyNeedsValidation = False
'    bCurrentlyValidating = False
'    bIgnoreRowChange = False
'    bIgnoreAutoTextClick = False
'    bIgnoreUpdates = False
'    bFirstGotFocus = False
'    bForcingAddCutting = False
'
'    AddTabDisableControls (False)
'
'    If Not bEdit Then
'        btnAutoAdd.Visible = True
'        btnViewAbbs.Visible = False
'    Else
'        btnAutoAdd.Visible = False
'        btnViewAbbs.Visible = True
'    End If
'
''   rsLitho_Dictionary.Close
''   Set rsLitho_Dictionary = Nothing
'
'
'    UpdateLithologies
'
    
    
exit_sub:
  Exit Sub
  
err_handler:
  'ThisModule = Me.Name & ".Initialise"
  LogError Err.Number, Err.Description, Me.Name & ".Initialise"
  Resume Next 'exit_sub
    
End Sub


Private Sub dbgCuttings_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    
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
    
' Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
    
' Set the approximate scroll bar position. Only
' nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
       ApproximatePosition = NewPosition
    dbgCuttings.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgCuttings_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub Form_Load()
Dim bEdit As Boolean
Dim sSQL As String
Dim sSQL_Lith As String
Dim sSQL_Head As String
Dim sSQL_Shape As String
Dim sParentFilter As String
Dim rs As ADODB.Recordset
Dim i As Long
Dim sCap As String
        
   On Error GoTo err_handler

   'set units conversion object
   Set cu = New PDSIUOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load cu.ConnectionString, Cur_DisplayUnit
    
   stbl = "tblMLGasData"
      
   SetupGridRecordSet
   
'   Set rs_Lithologies = New ADODB.Recordset  'this will be set by UpdateLithologies
'   rs_Lithologies.CursorLocation = adUseClient

   '
   'Set units labels on grid-column headings
   '
   
   'LagDepthMD
   Set fld = rsGasData.Fields("LagDepthMD")
   sCap = dbgCuttings.Columns(1).Caption
'   dbgCuttings.Columns(1).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)

   'TotalGas
   Set fld = rsGasData.Fields("TotalGas")
   sCap = dbgCuttings.Columns(2).Caption
'   dbgCuttings.Columns(2).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      
   Initialise 'bEdit, bShows
 
    
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
   Resume Next 'exit_sub
End Sub


Private Sub SetupGridRecordSet(Optional RecordId As String = "")
Dim sSQL As String
'Dim sParentFilter As String
'Dim i As Integer
    
   On Error GoTo err_handler
    
   sSQL = "SELECT LagDepthMD,TotalGas,C1,C2,C3,iC4,nC4,iC5,nC5,C6 " _
      & " FROM tblMLGasData " _
      & " WHERE HoleId = " & SqlChar(HoleId)

   sSQL = sSQL & "ORDER BY LagDepthMD "
    
    
   Set rsGasData = Nothing
   Set rsGasData = New ADODB.Recordset
   rsGasData.CursorLocation = adUseClient
   RWEB_Open
   rsGasData.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Cuttings.Properties("Update Criteria") = adCriteriaKey
   Set rsGasData.ActiveConnection = Nothing
   'rs_Cuttings("Interval_Top_Depth").Properties("Optimize") = True
   RWEB_Close
  
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
   Resume exit_sub
    
End Sub


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim Index As Long
Dim bm As Variant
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
        bm = rsGasData.Bookmark
        On Error GoTo err_handler
        
        rsGasData.AbsolutePosition = Index
      
        Select Case Col
            Case 0
              'GetUserData = rs_Cuttings![HoleId]
            Case 1
              Set fld = rsGasData.Fields("LagDepthMD")
              'X = cu.getX(stbl, fld.Name, fld.Value)
              X = fld.Value
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 2
              Set fld = rsGasData.Fields("TotalGas")
              'X = cu.getX(stbl, fld.Name, fld.Value)
              X = fld.Value
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 3
              Set fld = rsGasData.Fields("C1")
              'X = cu.getX(stbl, fld.Name, fld.Value)
              X = fld.Value
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 4
              Set fld = rsGasData.Fields("C2")
              'X = cu.getX(stbl, fld.Name, fld.Value)
              X = fld.Value
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 5
              Set fld = rsGasData.Fields("C3")
              'X = cu.getX(stbl, fld.Name, fld.Value)
              X = fld.Value
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 6
              Set fld = rsGasData.Fields("iC4")
              'X = cu.getX(stbl, fld.Name, fld.Value)
              X = fld.Value
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 7
              Set fld = rsGasData.Fields("nC4")
              'X = cu.getX(stbl, fld.Name, fld.Value)
              X = fld.Value
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rsGasData.Bookmark = bm
        
    End If
    
exit_function:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
  Resume Next
  
End Function


