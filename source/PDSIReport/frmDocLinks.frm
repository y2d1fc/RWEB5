VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Begin VB.Form frmDocLinks 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Linked Documents"
   ClientHeight    =   7845
   ClientLeft      =   -105
   ClientTop       =   435
   ClientWidth     =   12210
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7845
   ScaleWidth      =   12210
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraSourceView 
      Caption         =   "(S) View"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4230
      TabIndex        =   7
      Top             =   0
      Width           =   5625
      Begin VB.OptionButton optSourceView 
         Caption         =   "(S) (I) documents only"
         Height          =   405
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   180
         Value           =   -1  'True
         Width           =   3315
      End
      Begin VB.OptionButton optSourceView 
         Caption         =   "All documents for Well"
         Height          =   405
         Index           =   1
         Left            =   3480
         TabIndex        =   8
         Top             =   180
         Width           =   2115
      End
   End
   Begin VB.CommandButton cmdView 
      Caption         =   "&Use Document"
      Height          =   375
      Left            =   5160
      TabIndex        =   6
      Top             =   7380
      Width           =   1305
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   6660
      TabIndex        =   4
      Top             =   7380
      Width           =   1305
   End
   Begin VB.ComboBox cboSortOrder 
      Height          =   315
      Left            =   9960
      TabIndex        =   3
      Text            =   "Combo1"
      Top             =   90
      Width           =   2175
   End
   Begin VB.Frame fraDocCatTree 
      Caption         =   "Document Categories"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6825
      Left            =   90
      TabIndex        =   1
      Top             =   420
      Width           =   3015
      Begin MSComctlLib.TreeView tvwDocCats 
         Height          =   6405
         Left            =   120
         TabIndex        =   2
         Top             =   270
         Width           =   2745
         _ExtentX        =   4842
         _ExtentY        =   11298
         _Version        =   393217
         HideSelection   =   0   'False
         Indentation     =   353
         LabelEdit       =   1
         Style           =   7
         Appearance      =   1
      End
   End
   Begin VB.Frame fraLinkedDocs 
      Caption         =   "Linked Documents"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6825
      Left            =   3180
      TabIndex        =   0
      Top             =   420
      Width           =   8955
      Begin TrueDBGrid60.TDBGrid dbgLinkedDocs 
         Bindings        =   "frmDocLinks.frx":0000
         Height          =   6405
         Left            =   120
         OleObjectBlob   =   "frmDocLinks.frx":001C
         TabIndex        =   5
         Top             =   270
         Width           =   8715
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   90
      Top             =   90
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      UseMaskColor    =   0   'False
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocLinks.frx":451B
            Key             =   "open"
            Object.Tag             =   "open"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocLinks.frx":462D
            Key             =   "closed"
            Object.Tag             =   "closed"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocLinks.frx":473F
            Key             =   "open_selected"
            Object.Tag             =   "open_selected"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocLinks.frx":4851
            Key             =   "closed_selected"
            Object.Tag             =   "closed_selected"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmDocLinks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public PassBack As Boolean
Public DocPath As String

Private mvarSourceTableName As String
Private mvarSourceKeyId As String
Private mvarCurNode As Node
Private mvarSourceItem As String
Private mvarSourceTitle As String
Private mvarMode As Integer
Private mvarHoleID As String
Private mvarWellID As String

Private mvarLoading As Boolean
Private EventFiredByGridClick As Boolean

Private rs_Docs As ADODB.Recordset

Private Const C_MODE_VIEW = 0
Private Const C_MODE_EDIT = 1

Private Const C_NODE_OPENALL = "A_"
Private Const C_NODE_OPENHOLE = "H_"

Private Const C_NODE_PRIMARY = "PR_"
Private Const C_NODE_MAIN = "MA_"
Private Const C_NODE_MINOR = "MI_"
Private Const C_ROOT_NODE = "RT_"

Private Const C_IMAGE_CLOSED = "closed"
Private Const C_IMAGE_OPEN = "open"
Private Const C_IMAGE_OPEN_SELECTED = "open_selected"
Private Const C_IMAGE_CLOSED_SELECTED = "closed_selected"

'xxx
Const bWriteOK = False
Dim MaxRow As Long
Dim MaxCol As Long
Private Const abs_Start = 1          ' Absolute Position of first record in ADO recordsets
                                    ' This constant is used by TrueDBGrid to reference recordsets
                                    ' in unbound extended mode.
'xxx


Private Sub SetupButtons(DesiredMode As Integer)
    
   'Only allow edit mode if form is in that mode
   If DesiredMode = C_MODE_EDIT And mvarMode <> C_MODE_VIEW Then
   
'      btnAddNew.Enabled = bWriteOK
      If bWriteOK Then
'         btnEdit.Caption = "&Edit"
      Else
'         btnEdit.Caption = "&View"
      End If
'      btnDelete.Enabled = bWriteOK
      
      'Force view mode
   Else
'      btnAddNew.Enabled = bWriteOK
'      btnEdit.Caption = "&View"
'      btnDelete.Enabled = False
   End If

End Sub


Public Property Let EditMode(vData As Integer)
   mvarMode = vData
End Property


Public Property Let SourceTitle(vData As String)
    mvarSourceTitle = vData
End Property

Public Property Let SourceItem(vData As String)
    mvarSourceItem = vData
End Property

Public Property Let Well(vData As String)
    mvarWellID = vData
End Property

Public Property Let Hole(vData As String)
    mvarHoleID = vData
End Property

Public Property Let SourceKeyId(vData As String)
    mvarSourceKeyId = vData
End Property

Public Property Let SourceTableName(vData As String)
    mvarSourceTableName = vData
End Property


Private Sub SetupGridRecordSet(Optional RecordId As String = "")
Dim sSQL As String
Dim bShowWell As Boolean

    bShowWell = False
    
    On Error GoTo err_handler
    
    
    'If mvarCurNode Is Nothing Then GoTo exit_sub
    
    'Clear Recordset if it is already set
    Set rs_Docs = Nothing

    'sSQL = "SELECT LD.DocID, LD.WellID, LD.HoleID, MI.CatId, MI.CatMainID, MI.CatMinorID, LD.SeqNo, " & _
            " LD.SourceID, LD.SourceName, LD.DocTitle, LD.DocName, LD.DocType," & _
            " LD.DocPath, LD.DocAuthor, LD.DocDesc, LD.DocDateCreated, S.WellType " & _
            " FROM Linked_Docs LD INNER JOIN LU_Doc_Cat_Minor MI ON LD.CatMinorId = MI.CatMinorID" & _
            "   LEFT JOIN tblSideTrack S ON LD.HoleID = S.HoleID "
    sSQL = "SELECT LD.DocID, LD.WellID, LD.HoleID, MI.CatId, MI.CatMainID, MI.CatMinorID, LD.SeqNo, " & _
            " LD.SourceID, LD.SourceName, LD.DocTitle, LD.DocName, LD.DocType," & _
            " LD.DocPath, LD.DocAuthor, LD.DocDesc, LD.DocDateCreated, S.WellType, W.Well "
    'sSQL = sSQL & " FROM (tblSideTrack S INNER JOIN Well_Table W ON S.WellID = W.Seq) " _
            & " RIGHT OUTER JOIN Linked_Docs LD INNER JOIN " _
            & " LU_Doc_Cat_Minor MI ON LD.CatMinorID = MI.CatMinorID ON S.HoleID = LD.HoleID"
    sSQL = sSQL & " FROM ((tblSideTrack S INNER JOIN Well_Table W ON S.WellID = W.Seq) " _
            & " INNER JOIN Linked_Docs LD ON S.HoleID = LD.HoleID) " _
            & " INNER JOIN LU_Doc_Cat_Minor MI ON LD.CatMinorID = MI.CatMinorID "
    
    If Not mvarCurNode Is Nothing Then
        Select Case Left(mvarCurNode.Key, 3)
            
            Case C_ROOT_NODE 'No Where
                sSQL = sSQL & " WHERE LD.WellID = " & SqlChar(mvarWellID)
            Case C_NODE_PRIMARY
                sSQL = sSQL & " WHERE CatID = " & SqlChar(Right$(mvarCurNode.Key, Len(mvarCurNode.Key) - 5)) '3
                If Mid$(mvarCurNode.Key, 4, 2) = C_NODE_OPENHOLE Then
                    sSQL = sSQL & " AND LD.WellID = " & SqlChar(mvarWellID)
                Else
                    bShowWell = True
                End If
            Case C_NODE_MAIN
                sSQL = sSQL & " WHERE CatMainID = " & SqlChar(Right$(mvarCurNode.Key, Len(mvarCurNode.Key) - 5)) '3
                If Mid$(mvarCurNode.Key, 4, 2) = C_NODE_OPENHOLE Then
                    sSQL = sSQL & " AND LD.WellID = " & SqlChar(mvarWellID)
                Else
                    bShowWell = True
                End If
            
            Case C_NODE_MINOR
                sSQL = sSQL & " WHERE MI.CatMinorID = " & SqlChar(Right$(mvarCurNode.Key, Len(mvarCurNode.Key) - 5)) '3
                If Mid$(mvarCurNode.Key, 4, 2) = C_NODE_OPENHOLE Then
                    sSQL = sSQL & " AND LD.WellID = " & SqlChar(mvarWellID)
                Else
                    bShowWell = True
                End If
            
        End Select
    
    Else
        ' Don't return anything! - have to run an sql against grid to stop maxrow errors (crappy global!!!)
        sSQL = sSQL & " WHERE LD.WellID = " & SqlChar(mvarWellID)
    End If
    
    If mvarSourceKeyId <> "" Then
        'If Source item only then
        If optSourceView(0).Value = True Then
            sSQL = sSQL & " AND SourceId = " & SqlChar(mvarSourceKeyId)
        End If
    End If
    
    'Sorting
    Select Case cboSortOrder.ListIndex
        Case 0
            sSQL = sSQL & " ORDER BY WellType, SeqNo"
        Case 1
            sSQL = sSQL & " ORDER BY DocTitle, SeqNo"
        Case 2
            sSQL = sSQL & " ORDER BY DocName, SeqNo"
        Case 3
            sSQL = sSQL & " ORDER BY DocAuthor, SeqNo"
        Case Else
            sSQL = sSQL & " ORDER BY SeqNo"
    End Select
    
    dbgLinkedDocs.HoldFields
    dbgLinkedDocs.ClearFields

    RWEB_Open
    Set rs_Docs = Nothing
    Set rs_Docs = New ADODB.Recordset
    rs_Docs.CursorLocation = adUseClient
    rs_Docs.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
    Set rs_Docs.ActiveConnection = Nothing
    RWEB_Close

    MaxRow = rs_Docs.RecordCount
    MaxCol = 5
    dbgLinkedDocs.Rebind
        
    dbgLinkedDocs.Splits(0).Columns(4).Order = 0
    dbgLinkedDocs.Splits(0).Columns(4).Visible = bShowWell
    If bShowWell Then
        dbgLinkedDocs.Splits(0).LeftCol = 4
    End If
    
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_Docs.MoveFirst
            rs_Docs.Find "DocID = " & SqlChar(RecordId)
            If rs_Docs.EOF Then rs_Docs.MoveLast
        Else
            rs_Docs.MoveLast
        End If
        dbgLinkedDocs.Bookmark = MakeBookmark(rs_Docs.AbsolutePosition)
    End If


exit_sub:
   RWEB_Close
   Exit Sub
  
err_handler:
   'LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordset"
   Resume exit_sub

End Sub


Private Sub btnClose_Click()
    On Error GoTo err_handler
    
    Unload Me

exit_sub:
    Exit Sub
  
err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".btnClose_Click"
    Resume exit_sub

End Sub


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    
    Dim Index As Long
    Dim savebm As Variant
    Dim X As Variant
    Dim fld As ADODB.Field
    
    On Error GoTo err_handler
        
'   Figure out which recordset row the bookmark refers to
    Index = IndexFromBookmark(Bookmark, 0)

    
    If Index < abs_Start Or Index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        
        If rs_Docs.State <> adStateOpen Then
            GetUserData = Null
            GoTo exit_function
        End If
        
        On Error Resume Next
        savebm = rs_Docs.Bookmark
        On Error GoTo err_handler
        
        rs_Docs.AbsolutePosition = Index
        
        Select Case Col
            Case 0: GetUserData = rs_Docs.Fields("WellType").Value
            Case 1: GetUserData = rs_Docs.Fields("DocTitle").Value
            Case 2: GetUserData = rs_Docs.Fields("DocName").Value
            Case 3: GetUserData = rs_Docs.Fields("DocAuthor").Value
            Case 4:
                If Not IsNull(rs_Docs.Fields("Well").Value) Then
                    GetUserData = rs_Docs.Fields("Well").Value
                Else
                    GetUserData = ""
                End If
            Case Else
                'This should not happen!
                Debug.Assert True
        End Select

        On Error Resume Next
        rs_Docs.Bookmark = savebm
        
    End If
    
exit_function:
  Exit Function
  
err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
  Resume exit_function
  
End Function


Private Sub cboSortOrder_Click()
Dim rpos As Long
Dim CurDocId As String
   
   rpos = IndexFromBookmark(dbgLinkedDocs.GetBookmark(0), 0)
   If rpos >= abs_Start Then
      rs_Docs.AbsolutePosition = rpos
      CurDocId = rs_Docs.Fields("DocID").Value
      
      'Don't prevent Grid refreshing itself when loading form
      'If Not mvarLoading Then
      EventFiredByGridClick = False
      SetupGridRecordSet CurDocId
   End If

End Sub


Private Sub cmdView_Click()
Dim rpos As Long

   rpos = IndexFromBookmark(dbgLinkedDocs.GetBookmark(0), 0)
   If rpos >= abs_Start Then
      rs_Docs.AbsolutePosition = rpos
      
      If Len(rs_Docs.Fields("DocPath").Value) = 0 Then Exit Sub
      
'      If Not RunShellExecute("Open", rs_Docs.Fields("DocPath").Value, 0&, 0&, SW_SHOWNORMAL) Then
'         MsgBox "Unable to display the document using the given path. Please check it is valid.", vbInformation, "Incorrect Path"
'      End If
      DocPath = rs_Docs.Fields("DocPath").Value
      PassBack = True
      Unload Me
   End If

End Sub


Private Sub dbgLinkedDocs_Click()
    EventFiredByGridClick = True
End Sub


Private Sub dbgLinkedDocs_DblClick()
    cmdView_Click
End Sub


Private Sub dbgLinkedDocs_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid60.StyleDisp)
   If rs_Docs.State = adStateOpen Then
      rs_Docs.AbsolutePosition = Int(Bookmark)
      
      If rs_Docs.Fields("HoleID") <> mvarHoleID Then
          RowStyle.BackColor = &H8000000F    'Grey
      Else
          RowStyle.BackColor = &H80000005   'Window Background
      End If
   End If
End Sub


Private Sub dbgLinkedDocs_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim rpos As Long
Dim N As Node
    
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgLinkedDocs.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
      If rs_Docs.State = adStateOpen Then
        rs_Docs.AbsolutePosition = rpos
    
        If rs_Docs.Fields("HoleID") <> mvarHoleID Then
            SetupButtons C_MODE_VIEW
        Else
            SetupButtons C_MODE_EDIT
        End If
    
        If EventFiredByGridClick Then
            EventFiredByGridClick = False
            
            On Error Resume Next
            Set N = tvwDocCats.Nodes(C_NODE_MINOR & C_NODE_OPENHOLE & rs_Docs.Fields("CatMinorID").Value)
            If N Is Nothing Then
               Set N = tvwDocCats.Nodes(C_NODE_MINOR & C_NODE_OPENALL & rs_Docs.Fields("CatMinorID").Value)
            End If
            On Error GoTo err_handler
            
            If Not N Is Nothing Then
                tvwDocCats.SelectedItem = N
                ChangeSelectedNode tvwDocCats.SelectedItem
                SetupGridRecordSet rs_Docs.Fields("DocID").Value
            End If
        End If
      End If
    End If
    
exit_sub:
   Exit Sub
      
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".dbgLinkedDocs_RowColChange"
   Resume exit_sub

End Sub

Private Sub dbgLinkedDocs_SelChange(Cancel As Integer)
      Dim rpos As Long
    
      On Error GoTo err_handler
      
      rpos = IndexFromBookmark(dbgLinkedDocs.GetBookmark(0), 0)
      
      If rpos >= abs_Start Then rs_Docs.AbsolutePosition = rpos
        
exit_sub:
   Exit Sub
    
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".dbgLinkedDocs_SelChange"
   Resume exit_sub


End Sub

Private Sub dbgLinkedDocs_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid60.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer
    Dim j As Integer
    Dim RowsFetched As Integer
    Dim i As Long
    Dim NewPosition As Long
    Dim Bookmark As Variant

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
    If NewPosition >= 0 Then ApproximatePosition = NewPosition
      dbgLinkedDocs.ApproxCount = MaxRow
exit_sub:
   Exit Sub
  
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".dbgLinkedDocs_UnboundReadDataEx"
   Resume exit_sub

End Sub

Private Sub Form_Initialize()
    Set mvarCurNode = Nothing
    mvarMode = C_MODE_EDIT
    
    PassBack = False
End Sub

Private Sub Form_Load()
    Dim sCap As String
    
    mvarLoading = True
    
    On Error GoTo err_handler
    Screen.MousePointer = vbHourglass

    SetupTreeView
    EventFiredByGridClick = True
    SetupGridRecordSet

    cboSortOrder.AddItem "Sort by Hole", 0
    cboSortOrder.AddItem "Sort by Title", 1
    cboSortOrder.AddItem "Sort by Name", 2
    cboSortOrder.AddItem "Sort by Author", 3
        
    cboSortOrder.ListIndex = 1

    sCap = fraSourceView.Caption
    fraSourceView.Caption = Mid(sCap, 1, InStr(sCap, "(S") - 1) & mvarSourceTitle & Mid(sCap, InStr(sCap, "(S") + 3)
    
    sCap = optSourceView(0).Caption
    sCap = Mid(sCap, 1, InStr(sCap, "(S") - 1) & mvarSourceTitle & Mid(sCap, InStr(sCap, "(S") + 3)
    optSourceView(0).Caption = Mid(sCap, 1, InStr(sCap, "(I") - 1) & mvarSourceItem & Mid(sCap, InStr(sCap, "(I") + 3)
    

    If mvarSourceKeyId <> "" Then
        fraSourceView.Visible = True
    Else
        fraSourceView.Visible = False
    End If
    
    SetupButtons C_MODE_EDIT

    Screen.MousePointer = vbDefault
'    ShowStatus ("Ready")
    
exit_sub:
    mvarLoading = False
    Exit Sub
    
err_handler:
    
'    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume exit_sub
  
End Sub


Private Sub SetupTreeView()
Dim sSQL As String
Dim rs As Recordset
Dim N As Node
Dim sOpenMode As String

    On Error GoTo err_handler
    
    Set tvwDocCats.ImageList = ImageList1
    
    sSQL = "SELECT P.CatId, P.CatSeqNo, P.CatName, " & _
           " MA.CatMainId, MA.CatMainName, MA.CatMainSeqNo, " & _
           " MI.CatMinorId , MI.CatMinorName, MI.CatMinorSeqNo, P.OpenAll " & _
           " FROM (LU_Doc_Cat_Primary P left join LU_Doc_Cat_main MA on P.CatId = MA.CatId) " & _
           "   LEFT JOIN LU_Doc_Cat_Minor MI on MA.CatMainId = MI.CatMainId " & _
           " ORDER BY P.CatSeqNo,MA.CatMainSeqNo,MI.CatMinorSeqNo"
    
    RWEB_Open
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    'Setup tree
    tvwDocCats.Nodes.Clear
    
    Set N = tvwDocCats.Nodes.Add(, , C_ROOT_NODE, "All Categories", C_IMAGE_CLOSED)
    N.ExpandedImage = C_IMAGE_OPEN
    N.Expanded = True
    N.Selected = True
    
    If Not mvarSourceKeyId = "" Then
        ChangeSelectedNode tvwDocCats.SelectedItem
    End If
    
    'Add all records to tree (use resume next to handle duplicates)
    rs.MoveFirst
    While Not rs.EOF
        
        'Add Primary Doc category
        On Error Resume Next
        
        sOpenMode = C_NODE_OPENHOLE
        If Not IsNull(rs.Fields("OpenAll").Value) Then
            If rs.Fields("OpenAll").Value <> 0 Then
               sOpenMode = C_NODE_OPENALL
            End If
        End If
        
        Set N = tvwDocCats.Nodes.Add(C_ROOT_NODE, tvwChild, C_NODE_PRIMARY & sOpenMode & rs.Fields("CatId").Value, rs.Fields("CatName").Value, C_IMAGE_CLOSED)
        N.ExpandedImage = C_IMAGE_OPEN
        'Add Main Category if any
        If Not IsNull(rs.Fields("CatMainId").Value) Then
            Set N = tvwDocCats.Nodes.Add(C_NODE_PRIMARY & sOpenMode & rs.Fields("CatId").Value, tvwChild, C_NODE_MAIN & sOpenMode & rs.Fields("CatMainId").Value, rs.Fields("CatMainName").Value, C_IMAGE_CLOSED)
            N.ExpandedImage = C_IMAGE_OPEN
            'Add Minor Category if any
            If Not IsNull(rs.Fields("CatMinorId").Value) Then
                Set N = tvwDocCats.Nodes.Add(C_NODE_MAIN & sOpenMode & rs.Fields("CatMainId").Value, tvwChild, C_NODE_MINOR & sOpenMode & rs.Fields("CatMinorId").Value, rs.Fields("CatMinorName").Value, C_IMAGE_CLOSED)
                N.ExpandedImage = C_IMAGE_OPEN
            End If
        End If
        On Error GoTo err_handler
        
        rs.MoveNext
    Wend
    
exit_sub:
    RWEB_Close
    Set rs = Nothing
    Set N = Nothing
    Exit Sub
    
err_handler:
    
'    LogError Err.Number, Err.Description, Me.Name & ".SetupTreeView"
    Resume exit_sub

End Sub


Private Sub Form_Terminate()
    Set mvarCurNode = Nothing
End Sub

Private Sub optSourceView_Click(Index As Integer)
    Screen.MousePointer = vbHourglass
    EventFiredByGridClick = False
    SetupGridRecordSet
    Screen.MousePointer = vbDefault
End Sub


Private Sub tvwDocCats_DblClick()
    ChangeSelectedNode tvwDocCats.SelectedItem
End Sub

Private Sub ChangeSelectedNode(newnode As Node)
    If Not mvarCurNode Is Nothing Then
        mvarCurNode.Image = C_IMAGE_CLOSED
        mvarCurNode.ExpandedImage = C_IMAGE_OPEN
    End If
    Set mvarCurNode = newnode
    If Not mvarCurNode Is Nothing Then
        mvarCurNode.Image = C_IMAGE_CLOSED_SELECTED
        mvarCurNode.ExpandedImage = C_IMAGE_OPEN_SELECTED
    End If
End Sub


Private Sub tvwDocCats_NodeClick(ByVal Node As MSComctlLib.Node)
    Dim firstnode As Boolean
    On Error GoTo err_handler
    
    If mvarCurNode Is Nothing Then
        Set mvarCurNode = Node
        firstnode = True
    ElseIf mvarCurNode.Child Is Nothing Then
        mvarCurNode.Expanded = False
    End If
    If Node.Key <> mvarCurNode.Key Or firstnode Then
        ChangeSelectedNode tvwDocCats.SelectedItem
        EventFiredByGridClick = False
        SetupGridRecordSet
        If Not Node.Expanded Then Node.Expanded = True
    End If
    
    Set mvarCurNode = Node
    
exit_sub:
    Exit Sub
    
err_handler:
    
'    LogError Err.Number, Err.Description, Me.Name & ".tvwDocCats_NodeClick"
    Resume exit_sub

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


Private Function IndexFromBookmark(Bookmark As Variant, OffSet As Long) As Long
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
            Index = MaxRow + OffSet + abs_Start
        Else
            ' Bookmark refers to BOF. Since 0 is the index
            ' of the first record, we can use an index of
            ' -1 to represent BOF.
            Index = -1 + OffSet + abs_Start
        End If
    Else
        ' Convert string to long integer
        Index = Val(Bookmark) + OffSet
    End If
    

' Check to see if the row index is valid:
'   (0 <= Index < MaxRow).
' If not, set it to a large negative number to
' indicate that it is invalid.
    If Index >= abs_Start And Index < MaxRow + abs_Start Then
       IndexFromBookmark = Index
    Else
       IndexFromBookmark = -9999
    End If
End Function


Private Function GetRelativeBookmark(Bookmark As Variant, OffSet As Long) As Variant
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

    If Index < abs_Start Or Index >= MaxRow + abs_Start Then
        ' Index refers to a row before the first or after
        ' the last, so just return Null.
        GetRelativeBookmark = Null
    Else
        GetRelativeBookmark = MakeBookmark(Index)
    End If
End Function

