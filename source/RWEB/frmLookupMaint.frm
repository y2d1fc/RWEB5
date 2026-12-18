VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmLookupMaint 
   Caption         =   "Lookup Maintenance"
   ClientHeight    =   5535
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7785
   Icon            =   "frmLookupMaint.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5535
   ScaleWidth      =   7785
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   60
      TabIndex        =   2
      Top             =   5100
      Width           =   1215
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   3030
      TabIndex        =   0
      Top             =   5100
      Width           =   1215
   End
   Begin TrueDBGrid80.TDBGrid DataGrid 
      Height          =   4965
      Left            =   60
      TabIndex        =   1
      Top             =   60
      Width           =   4185
      _ExtentX        =   7382
      _ExtentY        =   8758
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Splits(0)._UserFlags=   0
      Splits(0).AllowSizing=   -1  'True
      Splits(0).RecordSelectorWidth=   688
      Splits(0).ScrollBars=   2
      Splits(0).DividerColor=   14215660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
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
      HeadLines       =   1
      FootLines       =   1
      TabAction       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   -2147483633
      RowDividerColor =   14215660
      RowSubDividerColor=   14215660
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
Attribute VB_Name = "frmLookupMaint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 60
Option Explicit


Dim rsData As ADODB.Recordset
'Private ThisModule As String
Private DataChanged As Boolean

Private NewLookupID As String

Public Enum FieldType
    ftUID = 0
    ftInteger = 1
    ftString = 2
    ftBoolean = 3
End Enum


Public LU_Caption As String
Public LU_SQLOrderBy As String
Public LU_SQLWhere As String
Public LU_SQLTable As String
Public LU_KEY_TYPE As FieldType

Private mcol_Field As Collection
Private mcol_Reference As Collection

Private nNewOnes As Long

'


Public Function InitLookup() As Boolean
Dim sSql As String
Dim lVar As Long
Dim iVar As Long
Dim objField As CField

Dim objColumn As TrueDBGrid80.Column
Dim viColumn As TrueDBGrid80.ValueItems
Dim sList() As String
Dim sValue() As String
Dim cItem As TrueDBGrid80.ValueItem
Dim bAllOK As Boolean

    On Error GoTo err_handler
    
    If Trim$(LU_Caption) = "" Then
        LU_Caption = "Lookup Maintenance"
    End If
    Me.Caption = LU_Caption
    
    With DataGrid
        Do While .Columns.Count > 0
            .Columns.Remove 0
        Loop
        
        For lVar = 1 To mcol_Field.Count
            Set objField = mcol_Field.Item(lVar)
            
            Set objColumn = .Columns.Add(.Columns.Count)
            
            With objColumn
                If lVar = 1 Or (objField.Caption = "Name") Then
                    .FetchStyle = TrueDBGrid80.FetchCellStyleConstants.dbgFetchCellStyleColumn   'fetchcellstyle  True
                End If
                
                .Visible = objField.Visible
                .Locked = Not .Visible
                .AllowSizing = .Visible
                .Caption = objField.Caption
                
                If .Visible Then
                    .Width = DataGrid.Width - .Left - DataGrid.VScrollWidth - (Screen.TwipsPerPixelX * 3)
                End If
                
                If objField.MaxLen > 0 Then
                    .DataWidth = objField.MaxLen
                End If
                
                If objField.DispDataType = ftInteger Then
                    .NumberFormat = "Edit Mask"
                    .EditMask = "##"
                End If
                
                If objField.DispDataType = ftBoolean Then
                    .ValueItems.Presentation = dbgCheckBox
                End If
                
                If objField.List <> "" Then
                    sList = Split(objField.List, "|")
                    Set viColumn = .ValueItems
                    
                    DataGrid.Splits(0).Columns(DataGrid.Splits(0).Columns.Count - 1).DropDownList = True
                    
                    viColumn.Presentation = dbgComboBox
                    viColumn.Translate = True
                    viColumn.MaxComboItems = 10
                    viColumn.Clear
                    
                    Set cItem = New TrueDBGrid80.ValueItem
                    
                    For iVar = 0 To UBound(sList)
                        sValue = Split(sList(iVar), ";")
                        cItem.value = sValue(0)
                        cItem.DisplayValue = sValue(UBound(sValue))
                        viColumn.Add cItem
                    Next iVar
                    
                End If
            End With
    
        Next lVar
    End With
    
    
    MaxCol = mcol_Field.Count
    
    DataChanged = False
  
    sSql = ""
    For lVar = 1 To mcol_Field.Count
        Set objField = mcol_Field.Item(lVar)
        If sSql = "" Then
            sSql = "SELECT " & objField.Name
        Else
            sSql = sSql & "," & objField.Name
        End If
    Next lVar
    
    If Trim$(LU_SQLTable) <> "" Then
        sSql = sSql & " FROM " & LU_SQLTable
    End If
    If Trim$(LU_SQLWhere) <> "" Then
        sSql = sSql & " WHERE " & LU_SQLWhere
    End If
    If Trim$(LU_SQLOrderBy) <> "" Then
        sSql = sSql & " ORDER BY " & LU_SQLOrderBy
    End If
      
    Set rsData = New ADODB.Recordset
    RWEB_Open
    rsData.CursorLocation = adUseClient
    rsData.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsData.Properties("Update Criteria") = adCriteriaKey
    Set rsData.ActiveConnection = Nothing
    RWEB_Close
    
    MaxRow = rsData.RecordCount
    DataGrid.ReBind
    DataGrid.ApproxCount = MaxRow
    
    
    If MaxRow > 0 Then
        rsData.MoveFirst
        DataGrid.Bookmark = MakeBookmark(rsData.AbsolutePosition)
    End If
        
    bAllOK = True
    
exit_sub:
    If Not (cItem Is Nothing) Then
        Set cItem = Nothing
    End If
    If Not (viColumn Is Nothing) Then
        Set viColumn = Nothing
    End If
    If Not (objColumn Is Nothing) Then
        Set objColumn = Nothing
    End If
    If Not (objField Is Nothing) Then
        Set objField = Nothing
    End If
    
    InitLookup = bAllOK
   RWEB_Close
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitLookup"
    bAllOK = False
    Resume exit_sub
    
End Function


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
      
    rsData.AbsolutePosition = index
    
    rsData.Delete
    
    DeleteRow = True
    DataChanged = True
    
    'update parent hole combo
    'SetParentHoleCombo
  
    
    'Calibrate scroll bars based on new dataset size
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
        bm = rsData.Bookmark
        On Error GoTo err_handler
        
        rsData.AbsolutePosition = index
        
        If Col >= 0 And Col <= (MaxCol - 1) Then
            GetUserData = rsData.fields(Col).value
        End If
     
        'Select Case Col
        '    Case 0: GetUserData = rsData.Fields(Col).Value '![ContractorTypeID]
        '    'Case 1: GetUserData = rsData![DataSourceID]
        '    Case 2: GetUserData = rsData![ContractorType]
        '    Case Else
        '        'this should not have happened!
        'End Select
        
        On Error Resume Next
        rsData.Bookmark = bm
        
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
Dim lNewSeq As Long
Dim sFilterStr As String
Dim rsKey As Recordset
Dim sSql As String
Dim objField As ADODB.Field
Dim lVar As Long
Dim aField As CField
ReDim ArrSeq(2, 0) As String
Dim nMaxArr As Long

    On Error GoTo err_handler

    If LU_KEY_TYPE = ftInteger Then
        'On Error Resume Next
        sSql = "SELECT MAX(" & rsData.fields(0).Name & ") FROM " & LU_SQLTable
        Set rsKey = New ADODB.Recordset
        RWEB_Open
        rsKey.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsKey.ActiveConnection = Nothing
        RWEB_Close
        lNewIntKey = rsKey.fields(0).value + 1 + nNewOnes
    End If
    
    nMaxArr = 0
    For lVar = 1 To mcol_Field.Count
        Set aField = mcol_Field(lVar)
        If aField.Sequence = True Then
            On Error GoTo Function_Start
            sSql = "SELECT MAX(" & aField.Name & ") FROM " & LU_SQLTable
            Set rsKey = New ADODB.Recordset
            RWEB_Open
            rsKey.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            Set rsKey.ActiveConnection = Nothing
            RWEB_Close
            
            lNewSeq = IIf(IsNull(rsKey.fields(0).value), 0, rsKey.fields(0).value)
            lNewSeq = lNewSeq + 1 + nNewOnes
            
            nMaxArr = nMaxArr + 1
            ReDim Preserve ArrSeq(2, nMaxArr)
            ArrSeq(1, nMaxArr) = aField.Name
            ArrSeq(2, nMaxArr) = CStr(lNewSeq)
        End If
    Next lVar
    
    
Function_Start:
    Err.Clear
    
    nNewOnes = nNewOnes + 1
    
    On Error GoTo err_handler
    
    'Since the grid row index of the last record is
    '(MaxRow), the next available index for the row
    'to be added is (MaxRow+1), so create a bookmark for
    'the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_Start)
    
    
    'Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
  
    'Add a new row to the dataset
    
    rsData.AddNew
 
    On Error Resume Next  'next statement sometimes fires a spurious FieldChangeCompleteError

retry:
    
    If LU_KEY_TYPE = ftUID Then
        NewLookupID = CreateGUID
        rsData.fields(0) = NewLookupID
        If Err.Number = -2147217887 Then
            'in FieldChangeCompleteError event adStatus argument is set to
            'adStatusErrorsOcurred, yet pError object is not set!
            'try again with a new guid
            Err.Clear
            GoTo retry
        End If
    ElseIf LU_KEY_TYPE = ftInteger Then
        On Error Resume Next
        rsData.fields(0) = lNewIntKey
    ElseIf LU_KEY_TYPE = ftString Then
        On Error Resume Next
        rsData.fields(0) = DataGrid.Columns(0).value
    End If
    
    On Error Resume Next
    For Each objField In rsData.fields
        If objField.Name = "DataSourceID" Then
            rsData.fields("DataSourceID").value = Cur_DataSource
        End If
        If objField.Name = "DateCreated" Then
            rsData.fields("DateCreated").value = Now()
        End If
        If objField.Name = "CreatedByID" Then
            rsData.fields("CreatedByID").value = gUserID
        End If
        If objField.Name = "SystemLocked" Then
            rsData.fields("SystemLocked").value = 0
        End If
    Next
    
    For lVar = 1 To UBound(ArrSeq)
        If rsData.fields(ArrSeq(1, lVar)).Type = adInteger Then
            rsData.fields(ArrSeq(1, lVar)) = CLng(ArrSeq(2, lVar))
        End If
    Next lVar
    
    On Error GoTo err_handler
    'rsData!DataSourceID = Cur_DataSource
    rsData.Update
    
    'Calibrate the scroll bars based on the new dataset size.
    DataGrid.ApproxCount = MaxRow
    
exit_function:
    If Not (rsKey Is Nothing) Then
        Set rsKey = Nothing
    End If
    If Not (aField Is Nothing) Then
        Set aField = Nothing
    End If
    If Not (objField Is Nothing) Then
        Set objField = Nothing
    End If
    
   RWEB_Close
    
    ReDim ArrSeq(2, 0)
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"
    Resume exit_function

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
       
        rsData.AbsolutePosition = index
        DataChanged = True
       
        If Col >= 0 And Col <= MaxCol - 1 Then
            If mcol_Field(Col + 1).DispDataType <> ftInteger Then
               'rsData.Fields(Col).Value = IIf(Len(Userval) = 0, Null, Userval)
               If Len(Userval) = 0 Then
                  rsData.fields(Col).value = Null
               Else
                  If (rsData.fields(Col).Type = adVarChar) Or (rsData.fields(Col).Type = adVarWChar) Then
                     rsData.fields(Col).value = Left$(Userval, rsData.fields(Col).DefinedSize)
                  Else
                     rsData.fields(Col).value = Userval
                  End If
               End If
            Else
                If IsNull(Userval) Then
                    rsData.fields(Col).value = Null
                Else
                    On Error Resume Next
                    lVar = 0
                    lVar = CLng(Userval)
                    On Error GoTo err_handler
                    rsData.fields(Col).value = lVar
                End If
            End If
        End If
       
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
    
    If DataChanged Then
        RWEB_Open
        Set rsData.ActiveConnection = cnRweb
        cnRweb.BeginTrans
        bInTrans = True
        rsData.UpdateBatch
        cnRweb.CommitTrans
        bInTrans = False
        Set rsData.ActiveConnection = Nothing
        DataChanged = False
        
    End If
    bCanClose = True
    
exit_sub:
    If Not (rsData.ActiveConnection Is Nothing) Then
        Set rsData.ActiveConnection = Nothing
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
    'If Err.Number = -2147217873 Then
    '    MsgBox "A record you are trying to insert already exsts in the system.", vbInformation, "Entry Duplication"
    'Else
        LogError Err.Number, Err.Description, Me.Name & ".btnClose_Click"
    'End If
    Resume exit_sub
    
End Sub


Private Sub btnDelete_Click()
Dim sMsg As String
Dim rsTest As ADODB.Recordset
Dim sSql As String
Dim sKey As String
Dim objReference As CReference
Dim bFound As Boolean
Dim lVar As Long
Dim bCanDelete As Boolean

    On Error Resume Next
    sKey = DataGrid.Columns(0).value
    If IsEmpty(sKey) Then GoTo CheckColumn1Value 'Exit Sub
    If IsNull(sKey) Then GoTo CheckColumn1Value ' Exit Sub
    If Trim$(sKey) = "" Then GoTo CheckColumn1Value ' Exit Sub
    GoTo ContinueDeleteCheck
    
CheckColumn1Value:
    sKey = DataGrid.Columns(1).value
    If IsEmpty(sKey) Then Exit Sub
    If IsNull(sKey) Then Exit Sub
    If Trim$(sKey) = "" Then Exit Sub
    GoTo ConfirmDelete
    
ContinueDeleteCheck:

    On Error GoTo err_handler
    
    bCanDelete = False
    bFound = False
    
    If mcol_Reference.Count = 0 Then
        bCanDelete = True
    End If
    
    RWEB_Open
    
    For lVar = 1 To mcol_Reference.Count
        Set objReference = mcol_Reference(lVar)
        
        sSql = "SELECT COUNT(*) FROM " & objReference.Table
        If (LU_KEY_TYPE = ftUID) Or (LU_KEY_TYPE = ftString) Then
            sSql = sSql & " WHERE " & objReference.Field & " = " & SqlChar(sKey)
        Else
            sSql = sSql & " WHERE " & objReference.Field & " = " & sKey
        End If
        
        Set rsTest = New ADODB.Recordset
        rsTest.CursorLocation = adUseClient
        rsTest.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsTest.ActiveConnection = Nothing
        
        If rsTest.State = adStateOpen Then
            If rsTest.EOF = False Then
                bCanDelete = True
                If rsTest.fields(0).value <> 0 Then
                    bFound = True
                End If
            End If
        End If
        If Not (rsTest Is Nothing) Then
            Set rsTest = Nothing
        End If
        
        If bFound Then
            Exit For
        End If
    Next lVar
    
ConfirmDelete:
    If bFound = True Then
        sMsg = "You are unable to delete this record as it is referenced elsewhere in the system."
        MsgBox sMsg, vbInformation, "Delete"
    Else 'If bCanDelete = True Then
        sMsg = "Delete Current Record?"
        If MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete") = vbYes Then
            DataGrid.Delete
        End If
    End If
    
exit_sub:
    If Not (rsTest Is Nothing) Then
        Set rsTest = Nothing
    End If
   RWEB_Close
    
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
    Resume exit_sub
    
End Sub

Private Sub DataGrid_BeforeUpdate(Cancel As Integer)
    Dim objField As CField
    Dim i As Integer
    
    For i = 1 To mcol_Field.Count
        Set objField = mcol_Field(i)
        If Not objField.AllowBlank And Len(DataGrid.Columns(i - 1).value) = 0 Then
            MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
            Cancel = True
            Exit Sub
        End If
        
        If LU_SQLTable = "LU_Basins" Then
            If i = 5 Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
        ElseIf LU_SQLTable = "Gas_Types" Then
            If i = 5 Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
        ElseIf LU_SQLTable = " LU_Litho_Dictionary LD " Then
            If i = 6 Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
        ElseIf LU_SQLTable = "LU_UserSet" Then
            If i = 4 Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
        ElseIf LU_SQLTable = "LU_Well_Elevations" Then
            If i = 4 Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
        ElseIf LU_SQLTable = " Wireline_Event_Codes wec " Then
            If (i = 3) Or (i = 4) Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
        ElseIf LU_SQLTable = "LU_IntegrityCodeTable" Then
            If (i = 4) Or (i = 5) Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
        ElseIf LU_SQLTable = "LU_Cat_Primary" Then
            If i = 5 Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
        ElseIf LU_SQLTable = "LU_Cat_Main" Then
            If i = 6 Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
        ElseIf LU_SQLTable = "LU_Srvy_Types" Then
            If i = 3 Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
            
        ElseIf LU_SQLTable = "LU_LWDClass" Then
            If i = 2 Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
            
        ElseIf LU_SQLTable = "LU_LWDSubClass" Then
            If i = 3 Then
               If Len(DataGrid.Columns(i - 1).value) = 0 Then
                   MsgBox "Please enter a value for " & objField.Caption, vbOKOnly, "Input Error"
                   Cancel = True
                   Exit Sub
               End If
            End If
        End If
        
    Next i
        
    Set objField = Nothing
    
End Sub

Private Sub DataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
Dim rpos As Long

   On Error GoTo err_handler
   
   If Col = 0 Then
      CellStyle.Locked = True
      CellStyle.BackColor = NOEDIT_BACKCOLOUR
   ElseIf Col = 1 Then
      If DataGrid.Columns(Col).Caption = "Name" Then
         
      
        'Dim rpos As Long
        rpos = IndexFromBookmark(Bookmark, 0)
      
      ' rs.Bookmark = Bookmark
      
        If rpos >= abs_Start Then
            rsData.AbsolutePosition = rpos
            'If rpos = 50 Then Stop
        Else
            Exit Sub
        End If
        
      If Not IsNull(rsData.fields("SystemLocked").value) Then
         If rsData.fields("SystemLocked").value <> 0 Then
            CellStyle.Locked = True
            CellStyle.BackColor = NOEDIT_BACKCOLOUR
         End If
      End If
         
         
      End If
   End If
    
err_handler:
   Exit Sub
End Sub


Private Sub Form_Initialize()
    LU_KEY_TYPE = ftUID
    
    Set mcol_Field = New Collection
    Set mcol_Reference = New Collection
    
    nNewOnes = 0
    MaxRow = 0
End Sub


Private Sub Form_Load()
 
    On Error GoTo err_handler
  
   FontFormControls Me
   
    With DataGrid
        .HeadLines = 1
        .HeadingStyle.BackColor = vb3DFace
        .HeadingStyle.Font.Bold = False

        .AllowColMove = False
        
        'Setup read-write security
        .AllowAddNew = bWriteOK
        .AllowDelete = False
       
        'Don't allow deletions at all
        btnDelete.Enabled = False 'bWriteOK
        btnDelete.Visible = False
        
        If bAllowDelete Then
            btnDelete.Enabled = True    'Override from command-line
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
Dim objField As CField
Dim sFirstColLeft As Single
    
    If Me.Height < 6000 Then Me.Height = 6000
    If Me.Width < 4710 Then Me.Width = 4710
    
    btnClose.Left = Me.ScaleWidth - btnClose.Width - (Screen.TwipsPerPixelX * 4)
    btnClose.Top = Me.ScaleHeight - btnClose.Height - (Screen.TwipsPerPixelY * 4)
    
    btnDelete.Move (Screen.TwipsPerPixelX * 4), btnClose.Top
    
    DataGrid.Move (Screen.TwipsPerPixelX * 4), (Screen.TwipsPerPixelY * 6), Me.ScaleWidth - (Screen.TwipsPerPixelX * 8), btnClose.Top - (Screen.TwipsPerPixelY * 12)
    
    
    For lVar = 0 To DataGrid.Columns.Count - 1
        'Set objField = mcol_Field.Item(lVar)
        If DataGrid.Columns(lVar).Visible = True Then
            sFirstColLeft = DataGrid.Columns(lVar).Left
            Exit For
        End If
    Next lVar
    
    sWidth = (DataGrid.Width - sFirstColLeft - DataGrid.VScrollWidth - (Screen.TwipsPerPixelX * 3)) / 100

    For lVar = 1 To mcol_Field.Count
        Set objField = mcol_Field.Item(lVar)
        
        If objField.Visible Then
            DataGrid.Columns(lVar - 1).Width = sWidth * objField.Width ' - (Screen.TwipsPerPixelX * 1)
        End If
    Next

    If Not (objField Is Nothing) Then
        Set objField = Nothing
    End If
    
End Sub


Private Sub Form_Terminate()
    Set mcol_Field = Nothing
    Set mcol_Reference = Nothing
End Sub


Private Sub Form_Unload(Cancel As Integer)
    
    If Not (rsData Is Nothing) Then
        If rsData.State <> adStateClosed Then
            rsData.Close
        End If
        Set rsData = Nothing
    End If
    
    RWEB_Close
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
    If KeyAscii = 17 Then
        DataGrid.EditActive = True
    End If
End Sub


Private Sub DataGrid_LostFocus()

   On Error Resume Next

   If DataGrid.DataChanged Then
      DataGrid.Update
   End If
   
   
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

'x    NewSideTrackParentID = HoleId

    'Loop over all the columns of the row, storing non-Null values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        'Note that since only one row of data may be
        'added at a time, the first index of the row
        'buffer Value array is always 0.
        NewVal = RowBuf.value(0, i)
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
        rsData.Update
        DataChanged = True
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
            RowBuf.value(i, j) = GetUserData(Bookmark, ColIndex)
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
        If Not IsNull(RowBuf.value(0, i)) Then
            If Not StoreUserData(WriteLocation, i, RowBuf.value(0, i)) Then
                RowBuf.RowCount = 0 ' Tell the grid the
                                    ' update failed, so
            Else                    ' exit the event.
               icount = icount + 1
            End If
        End If
    Next i
    
    If icount > 0 Then
        rsData.Update
        DataChanged = True
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundWriteData"
    Resume exit_sub
    
End Sub


Public Sub AddField(ByVal sName As String, ByVal sCaption As String, ByVal bVisible As Boolean, ByVal nWidth As Single, ByVal bAllowBlanks As Boolean, Optional nMaxLen As Integer = -1, Optional bSequence As Boolean = False, Optional sList As String = "", Optional iDataType As FieldType = ftString)
Dim objField As CField

    On Error GoTo err_handler
    
    Set objField = New CField
    
    With objField
        .Caption = sCaption
        .Name = sName
        .Visible = bVisible
        .Width = nWidth
        .AllowBlank = bAllowBlanks
        If Not IsEmpty(nMaxLen) Then
            If nMaxLen <= 0 Then nMaxLen = -1
            .MaxLen = nMaxLen
        End If
        If Not IsEmpty(bSequence) Then
            If bSequence <> True Then bSequence = False
            .Sequence = bSequence
        End If
        If Not IsEmpty(sList) Then
            .List = sList
        End If
        If Not IsEmpty(iDataType) Then
            .DispDataType = iDataType
        End If
    End With
    
    mcol_Field.Add objField
    
exit_sub:
    If Not (objField Is Nothing) Then
        Set objField = Nothing
    End If
    Exit Sub
    
err_handler:
    Resume exit_sub

End Sub


Public Sub AddReference(ByVal sTable As String, ByVal sField As String)
Dim objReference As CReference

    On Error GoTo err_handler
    
    Set objReference = New CReference
    
    With objReference
        .Table = sTable
        .Field = sField
    End With
    
    mcol_Reference.Add objReference
    
exit_sub:
    If Not (objReference Is Nothing) Then
        Set objReference = Nothing
    End If
    Exit Sub
    
err_handler:
    Resume exit_sub
    
End Sub

