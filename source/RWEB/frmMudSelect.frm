VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmMudSelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Mud Selection"
   ClientHeight    =   3195
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6480
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   6480
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3360
      TabIndex        =   3
      Top             =   2520
      Width           =   1215
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "&OK"
      Height          =   375
      Left            =   1800
      TabIndex        =   2
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Mud"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2295
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6135
      Begin TrueDBGrid80.TDBGrid dbgMudSelect 
         Height          =   1935
         Left            =   120
         OleObjectBlob   =   "frmMudSelect.frx":0000
         TabIndex        =   1
         Top             =   240
         Width           =   5895
      End
   End
End
Attribute VB_Name = "frmMudSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private rs_MudSelect As ADODB.Recordset
'Private db As DAO.Database
Public lMudSelect As String

'Units of Measure conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field

Dim fNames() As Variant
Dim fCols() As Variant
Dim fEdit() As Variant
Dim fmt() As Variant


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    Dim index As Long
    Dim bm As Variant
    Dim fName As String
    Dim X As Variant
    
    On Error GoTo err_handler
        
'   Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        On Error Resume Next
        bm = rs_MudSelect.Bookmark
        On Error GoTo err_handler
        
        rs_MudSelect.AbsolutePosition = index
        fName = dbgMudSelect.Columns(Col).DataField
        
      Select Case Col
        Case 3 To 5, 7 To 14, 16, 18, 19, 21, 22, 25 To 31
        
        ' UOM conversion
          Set fld = rs_MudSelect.Fields(fName)
          X = cu.getX(stbl, fld.Name, fld.Value)
          GetUserData = Format(X, Getfmt(Col))
          
        Case 0
          GetUserData = Format(rs_MudSelect.Fields(fName), "DD-Mmm-YYYY")
          
        Case 24
          GetUserData = Format(rs_MudSelect.Fields(fName), "DD-Mmm-YYYY hh:mm AM/PM")
        
        Case Else
          GetUserData = rs_MudSelect.Fields(fName)
          
      End Select
        
      On Error Resume Next
      rs_MudSelect.Bookmark = bm
      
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
   Resume Next 'exit_function
  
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

Private Sub btnCancel_Click()
frmLoggingSuite.Retval = Cancel
Hide
End Sub

Private Sub btnOK_Click()
If rs_MudSelect.RecordCount > 0 Then
    Screen.MousePointer = vbHourglass
    lMudSelect = rs_MudSelect.Fields("WMAuto").Value
    frmLoggingSuite.Retval = ok
    Hide
Else
    MsgBox "No Mud Record Selected", vbOKOnly + vbInformation, "Error"
End If
End Sub


Private Sub dbgMudSelect_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

    Dim rpos As Long
  
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgMudSelect.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then _
      rs_MudSelect.AbsolutePosition = rpos
      

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgMudSelect_RowColChange"
  Resume exit_sub
      
       
End Sub

Private Sub dbgMudSelect_SelChange(Cancel As Integer)
    Dim rpos As Long
  
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgMudSelect.GetBookmark(0), abs_Start)
    
    If rpos >= abs_Start Then _
      rs_MudSelect.AbsolutePosition = rpos
      

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgMudSelect_RowColChange"
  Resume exit_sub
      
End Sub

Private Sub dbgMudSelect_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
 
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
     dbgMudSelect.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgMudSelect_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub Form_Load()
Dim objColumn As TrueDBGrid80.Column
Dim sCap As String
Dim sSQL As String
Dim i As Integer

    
'This procedure initialises the logging data source and sets up the form.
On Error GoTo err_handler

   FontFormControls Me
   
' set units conversion object
  Set cu = frmLoggingSuite.cu
  stbl = "Wireline_Mud_Table"

  fNames = Array("Date_Mud_Check", "Mud_Type", "Mud_Name", "Mud_Viscosity", "Mud_Weight", _
    "Mud_Fluid_Loss", "Mud_pH", "Mud_PV", "Mud_YP", "Mud_Solids_pc", "Mud_KCl_pc", _
    "Mud_Salinity", "Mud_Chlorides", "Mud_NaCl_Eqv", "Mud_Barite_pc", "Estimated_Rmf", _
    "Electrical_Stability", "Ester_Water_Ratio", "WP_Salinity", "WP_CaCL2", _
    "TracerName", "TracerValue", "Hot_Mud_Weight", "Sample_From", "Date_Time_Circ_Stopped", _
    "Circ_Time", "Rm", "Rm_Temp", "Rmf", "Rmf_Temp", "Rmc", "Rmc_Temp", "Comments")
    
  fEdit = Array("Date Mud Check", "Mud Type", "Mud Name", "Mud Viscosity (x)", "Mud Weight (x)", _
    "Mud Fluid Loss (x)", "Mud pH", "Mud PV (x)", "Mud YP (x)", "Mud Solids (x)", "Mud KCl (x)", _
    "Mud Salinity (x)", "Mud Chlorides (x)", "Mud NaCl Eqv (x)", "Mud Barite (x)", "Estimated Rmf (x)", _
    "Electrical Stability (x)", "Ester Water Ratio", "WP Salinity (x)", "WP CaCL2 (x)", _
    "Tracer Name", "Tracer Value (x)", "Hot Mud Weight (x)", "Sample From", "Date Time Circ Stopped", _
    "Circ Time (x)", "Rm (x)", "Rm Temp (x)", "Rmf (x)", "Rmf Temp (x)", "Rmc (x)", "Rmc Temp (x)", "Comments")
  
  '                                                                           3                   4
  '   fEdit = Array("Date Mud Check", "Mud Type", "Mud Name", "Mud Viscosity (x)", "Mud Weight (x)", _
  '                   5                     7           8               9              10
  '  "Mud Fluid Loss (x)", "Mud pH", "Mud PV (x)", "Mud YP (x)", "Mud Solids (x)", "Mud KCl (x)", _
  '            11               12                  13                14
  '  "Mud Salinity (x)", "Mud Chlorides (x)", "Mud NaCl Eqv (x)", "Mud Barite (x)", "Estimated Rmf", _
  '            16                                            18                 19
  '  "Electrical Stability (x)", "Ester Water Ratio", "WP Salinity (x)", "WP CaCL2 (x)", _
  '                       21                   22
  '  "Tracer Name", "Tracer Value (x)", "Hot Mud Weight (x)", "Sample From", "Date Time Circ Stopped", _
  '       25             26           27          28           29             30           31
  '  "Circ Time (x)", "Rm (x)", "Rm Temp (x)", "Rmf (x)", "Rmf Temp (x)", "Rmc (x)", "Rmc Temp (x)", "Comments")
    
  fCols = Array(3, 4, 5, 7, 8, 9, 10, 11, 12, 13, 14, 16, 18, 19, 21, 22, 25, _
    26, 27, 28, 29, 30, 31)
    
  fmt = Array("0.00", "0.00", "0.00", "0.00", "0.00", "0", "0", "0", "0", "0", "0", _
     "0", "0", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00")
    
    
' setup grid
  With dbgMudSelect
    Do While .Columns.Count > 0
        .Columns.Remove 0
    Loop
    
  ' Define grid columns
    For i = LBound(fNames) To UBound(fNames)
      Set objColumn = .Columns.Add(.Columns.Count)
      With objColumn
        .Visible = True
        .Locked = True
        .AllowSizing = True
        .Caption = fEdit(i)
        .DataField = fNames(i)
      End With
    Next
  End With
  
    
  sSQL = _
    "SELECT     WMAuto, Date_Mud_Check, Mud_Type, Mud_Name, Mud_Viscosity, Mud_Weight," _
  & "           Mud_Fluid_Loss, Mud_pH, Mud_PV, Mud_YP, Mud_Solids_pc, Mud_KCl_pc, " _
  & "           Mud_Salinity, Mud_Chlorides, Mud_NaCl_Eqv, Mud_Barite_pc, Estimated_Rmf, " _
  & "           Electrical_Stability, Ester_Water_Ratio, WP_Salinity, WP_CaCL2, " _
  & "           TracerName, TracerValue, Hot_Mud_Weight, Sample_From, " _
  & "           Date_Time_Circ_Stopped, Circ_Time, Rm, Rmf, Rmc, Rm_Temp, " _
  & "           Rmf_Temp, Rmc_Temp, Comments " _
  & "FROM       Wireline_Mud_Table " _
  & "WHERE      (Wireline_Mud_Table.[WHAuto]= " & SqlChar(frmLoggingSuite.lCurrentLoggingSuiteId) & ")" _
  & "ORDER BY   Wireline_Mud_Table.Date_Mud_Check"
      

  Set rs_MudSelect = New ADODB.Recordset 'db.OpenRecordset(sSQL, dbOpenDynaset)
  RWEB_Open
  rs_MudSelect.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_MudSelect.ActiveConnection = Nothing
   RWEB_Close

  If Not rs_MudSelect.EOF Then
      rs_MudSelect.MoveFirst
      frmLoggingSuite.Retval = ok
      MaxRow = rs_MudSelect.RecordCount
      MaxCol = UBound(fNames) - LBound(fNames) + 1
      dbgMudSelect.Rebind
      dbgMudSelect.Bookmark = MakeBookmark(rs_MudSelect.AbsolutePosition)
  Else
      frmLoggingSuite.Retval = Cancel
  End If
    
'
' set units labels on grid-column headings
'
  For i = LBound(fCols) To UBound(fCols)
    Set fld = rs_MudSelect.Fields(fNames(fCols(i)))
    sCap = dbgMudSelect.Columns(fCols(i)).Caption
    dbgMudSelect.Columns(fCols(i)).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  Next
    
    
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub

End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  
  If Not rs_MudSelect Is Nothing Then
    rs_MudSelect.Close
    Set rs_MudSelect = Nothing
  End If
  
  'db.Close
  'Set db = Nothing
  
End Sub
