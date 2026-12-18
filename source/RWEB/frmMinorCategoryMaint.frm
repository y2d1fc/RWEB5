VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmMinorCategoryMaint 
   Caption         =   "Maintain Minor Categories"
   ClientHeight    =   5730
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11910
   Icon            =   "frmMinorCategoryMaint.frx":0000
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
         Left            =   1440
         TabIndex        =   4
         Text            =   "cboPrimaryCat"
         Top             =   0
         Width           =   2685
      End
      Begin VB.Label Label1 
         Caption         =   "Primary Category"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   60
         TabIndex        =   5
         Top             =   60
         Width           =   1365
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
      TabIndex        =   2
      Top             =   420
      Width           =   10035
      _ExtentX        =   17701
      _ExtentY        =   8493
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Splits(0)._UserFlags=   0
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowDelete     =   -1  'True
      AllowAddNew     =   -1  'True
      DataMode        =   2
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      TabAction       =   1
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
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&"
      _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
      _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(16)  =   "RecordSelectorStyle:id=65,.parent=2,.namedParent=67"
      _StyleDefs(17)  =   "FilterBarStyle:id=68,.parent=1,.namedParent=70"
      _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
      _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4,.alignment=2"
      _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
      _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
      _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
      _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
      _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
      _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
      _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
      _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=66,.parent=65"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=69,.parent=68"
      _StyleDefs(30)  =   "Named:id=29:Normal"
      _StyleDefs(31)  =   ":id=29,.parent=0"
      _StyleDefs(32)  =   "Named:id=30:Heading"
      _StyleDefs(33)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(34)  =   ":id=30,.wraptext=-1"
      _StyleDefs(35)  =   "Named:id=31:Footing"
      _StyleDefs(36)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(37)  =   "Named:id=32:Selected"
      _StyleDefs(38)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(39)  =   "Named:id=33:Caption"
      _StyleDefs(40)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(41)  =   "Named:id=34:HighlightRow"
      _StyleDefs(42)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(43)  =   "Named:id=35:EvenRow"
      _StyleDefs(44)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(45)  =   "Named:id=36:OddRow"
      _StyleDefs(46)  =   ":id=36,.parent=29"
      _StyleDefs(47)  =   "Named:id=67:RecordSelector"
      _StyleDefs(48)  =   ":id=67,.parent=30"
      _StyleDefs(49)  =   "Named:id=70:FilterBar"
      _StyleDefs(50)  =   ":id=70,.parent=29"
   End
End
Attribute VB_Name = "frmMinorCategoryMaint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 60
Option Explicit

Dim rsMinor As ADODB.Recordset
Dim rsClone As ADODB.Recordset

Private Const C_MAIN_CAT_NAME = "Main Cat."

Private DataChanged As Boolean
Private bInTrans As Boolean
Private PrimaryArr() As String

Private mvarPrimaryId As String   'Current Primary Category Id

Private Sub DoBatchUpdate()
    Dim sSql As String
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
    Dim sSql As String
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
        
       'CatMinorShort
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Short Name"
            .DataWidth = 5
            .Width = 800
        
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
    
    MaxCol = 7
    
    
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
    Resume Next 'exit_sub
    
End Function
Private Sub SetupGridRecordSet()
    Dim sSql As String
    
    On Error GoTo err_handler
    
    sSql = "SELECT    CatMinorID, CatMainID, CatMinorSeqNo, CatMinorName, CatMinorShort, CatMinorDesc, CatID" _
      & "   FROM      LU_Cat_Minor " _
      & "   WHERE     CatID = " & SqlChar(mvarPrimaryId) _
      & "   ORDER BY  CatMinorSeqNo"
      
      
    If Not rsMinor Is Nothing Then rsMinor.Close
    Set rsMinor = Nothing
    Set rsMinor = New ADODB.Recordset
    RWEB_Open
    Set rsMinor.ActiveConnection = cnRweb
    rsMinor.CursorLocation = adUseClient
    rsMinor.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsMinor.Properties("Update Criteria") = adCriteriaKey
    Set rsMinor.ActiveConnection = Nothing
   RWEB_Close
    
    MaxRow = rsMinor.RecordCount
    DataGrid.HoldFields
    DataGrid.ReBind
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
            Case 3: GetUserData = rsMinor![CatMinorShort]
            Case 4: GetUserData = rsMinor![CAtMinorDesc]
            Case 5: GetUserData = rsMinor![CatMinorSeqNo]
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
Dim sSql As String

    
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
    rsMinor.fields("CatMinorId").Value = CreateGUID
    rsMinor.fields("CatID").Value = PrimaryArr(cboPrimaryCat.ListIndex)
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
            Case 3: rsMinor![CatMinorShort] = IIf(Len(Userval) = 0, Null, Userval)
            Case 4: rsMinor![CAtMinorDesc] = IIf(Len(Userval) = 0, Null, Userval)
            Case 5: rsMinor![CatMinorSeqNo] = IIf(Len(Userval) = 0, Null, Userval)
            
            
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
    Dim sSql As String
    
    
    On Error GoTo err_handler
  
    rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)
    If rpos > 0 Then
      rsMinor.AbsolutePosition = rpos
      sMsg = "Confirm Delete of Minor Category - " & rsMinor.fields("CatMinorName").Value & "?"
      If MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete") = vbYes Then
        
        'Make sure you can delete the record
        sSql = "SELECT COUNT(*) FROM Lessons_Learnt " & _
               "WHERE LLCatMinorId = " & SqlChar(rsMinor.fields("CatMinorId").Value)
        Set rsTest = New ADODB.Recordset
        RWEB_Open
        rsTest.CursorLocation = adUseClient
        rsTest.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsTest.ActiveConnection = Nothing
        RWEB_Close
        If rsTest.State = adStateOpen Then
            If rsTest.fields(0).Value > 0 Then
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
        DataGrid.ReBind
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
    Dim sSql As String
    Dim rsTest As ADODB.Recordset
    
    On Error GoTo err_handler
    
    'Assume cancel unless user can actually delete
    Cancel = True
    
    sMsg = "Confirm Delete of Minor Category - " & rsMinor.fields("CatMinorName").Value & "?"
    If MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete") = vbYes Then

        'Make sure you can delete the record
        sSql = "SELECT COUNT(*) FROM Lessons_Learnt " & _
               "WHERE LLCatMinorId = " & SqlChar(rsMinor.fields("CatMinorId").Value)
        Set rsTest = New ADODB.Recordset
        RWEB_Open
        rsTest.CursorLocation = adUseClient
        rsTest.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsTest.ActiveConnection = Nothing
        RWEB_Close
        If rsTest.State = adStateOpen Then
            If rsTest.fields(0).Value > 0 Then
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
    
    For i = 1 To 5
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
        .AllowDelete = False ' bWriteOK
        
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
    
    If (ColIndex = 1) Or (ColIndex = 2) Or (ColIndex = 3) Or (ColIndex = 4) Or (ColIndex = 5) Or (ColIndex = 6) Then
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
            NewVal = DataGrid.Columns(i).defaultValue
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
    Dim sSql As String

    On Error GoTo err_handler
 
    sSql = "SELECT CatID,CatName " _
        & " FROM LU_Cat_Primary " _
        & " ORDER BY CatSeqNo"
        
    Set rsPrimary = New ADODB.Recordset
    RWEB_Open
    rsPrimary.CursorLocation = adUseClient
    rsPrimary.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsPrimary.ActiveConnection = Nothing
   RWEB_Close
    
    cboPrimaryCat.Clear
    
    'Reset Primary Array (holds guids against names)
    ReDim PrimaryArr(0)
    
    Do While Not rsPrimary.EOF
      If Not IsNull(rsPrimary.fields("CatID").Value) Then
            cboPrimaryCat.AddItem rsPrimary.fields("CatName").Value
            PrimaryArr(UBound(PrimaryArr)) = rsPrimary.fields("CatId").Value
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
    Dim sSql As String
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
    sSql = "SELECT CatMainID,CatMainName " _
        & " FROM LU_Cat_Main " _
        & " WHERE CatID = " & SqlChar(mvarPrimaryId) _
        & " ORDER BY CatMainSeqNo"
        
    Set rsMain = New ADODB.Recordset
    RWEB_Open
    
    rsMain.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsMain.ActiveConnection = Nothing
   RWEB_Close
   
    If rsMain.State <> adStateClosed Then
        
        Do While Not rsMain.EOF
            
            If Not IsNull(rsMain.fields(0).Value) Then
                Set cItem = New TrueDBGrid80.ValueItem
                cItem.Value = rsMain.fields(0).Value
                If Not IsNull(rsMain.fields(1).Value) Then
                    cItem.DisplayValue = rsMain.fields(1).Value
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
