VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmFormationMaint 
   Caption         =   "Maintain Formations"
   ClientHeight    =   5730
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11910
   Icon            =   "frmFormationMaint.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5730
   ScaleWidth      =   11910
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   375
      Left            =   0
      ScaleHeight     =   315
      ScaleWidth      =   11850
      TabIndex        =   3
      Top             =   0
      Width           =   11910
      Begin VB.CheckBox chkAllBasins 
         Caption         =   "Look in all basins"
         Height          =   285
         Left            =   8250
         TabIndex        =   9
         Top             =   30
         Width           =   1605
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "Search"
         Height          =   315
         Left            =   7320
         TabIndex        =   8
         Top             =   0
         Width           =   705
      End
      Begin VB.TextBox txtFormation 
         Height          =   315
         Left            =   4800
         TabIndex        =   6
         Top             =   0
         Width           =   2475
      End
      Begin VB.ComboBox cboBasin 
         Height          =   315
         Left            =   690
         TabIndex        =   4
         Text            =   "Combo1"
         Top             =   0
         Width           =   2685
      End
      Begin VB.Label Label2 
         Caption         =   "Find Formation"
         Height          =   315
         Left            =   3630
         TabIndex        =   7
         Top             =   60
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Basin"
         Height          =   180
         Left            =   120
         TabIndex        =   5
         Top             =   60
         Width           =   495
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
      Top             =   390
      Width           =   10035
      _ExtentX        =   17701
      _ExtentY        =   8493
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Splits(0)._UserFlags=   0
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).RecordSelectorWidth=   688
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
Attribute VB_Name = "frmFormationMaint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 60
Option Explicit


Dim rsData As ADODB.Recordset
Dim rsClone As ADODB.Recordset
Dim rsWellFormation As ADODB.Recordset
Private DataChanged As Boolean
Private bInTrans As Boolean
Dim ThisBasinID As Long
Private Sub DoBatchUpdate()
  On Error GoTo err_handler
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
  
exit_sub:
    RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
  Resume exit_sub
    
End Sub

'
Private Sub SetupStatusCombo(This_dbgcol As TrueDBGrid80.Column)
  Dim FormationStatus() As Variant
  Dim i As Long
  Dim cItem As TrueDBGrid80.ValueItem
  
  FormationStatus = Array("Informal", " described", "Briefly described", _
    "Probably misspelt", "Defined", "Fully described", "Redefined", _
    "reserved", "Mentioned")
    
  Set cItem = New TrueDBGrid80.ValueItem
  With This_dbgcol
    .ValueItems.Clear
    .ValueItems.Presentation = dbgComboBox
    '.ValueItems.Presentation = dbgComboBox
    .DropDownList = True
    For i = LBound(FormationStatus) To UBound(FormationStatus)
      cItem.Value = FormationStatus(i)
      .ValueItems.Add cItem
    Next
    
  End With
    
End Sub

Public Function InitLookup() As Boolean
Dim sSql As String
Dim lVar As Long
Dim iVar As Long
Dim objColumn As TrueDBGrid80.Column
Dim bAllOK As Boolean

On Error GoTo err_handler

' keep track of formation tops in use
  sSql = "SELECT   FormationID, BasinId FROM Well_Formation_Tops_Table"
          
  Set rsWellFormation = New ADODB.Recordset
  rsWellFormation.CursorLocation = adUseClient
  RWEB_Open
  rsWellFormation.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
  Set rsWellFormation.ActiveConnection = Nothing
  RWEB_Close
        
      
    
    
    With DataGrid
        Do While .Columns.Count > 0
            .Columns.Remove 0
        Loop
        

       'Formation Name
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Formation Name"
            .DataWidth = 50
            .FetchStyle = TrueDBGrid80.FetchCellStyleConstants.dbgFetchCellStyleColumn
        End With
        
       'Preferred_name
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Preferred Name"
            .DataWidth = 50
        End With
    
       'Old_name
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Old Name"
            .DataWidth = 50
        End With
        
       'AGSO_Id
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = False
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "AGSO_Id"
        End With
    
       'Currency
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Alignment = dbgCenter
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Current?"
            .DataWidth = 0
            .ValueItems.Presentation = dbgCheckBox
        End With
        
       'Status
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Status"
            .DataWidth = 0
            
            SetupStatusCombo objColumn
        End With
                 
       'Age_min
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Age Min"
            .DataWidth = 0
        End With
           
       'Age_max
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Age Max"
            .DataWidth = 0
        End With
            
       'Parent_unit
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Parent Unit"
            .DataWidth = 0
        End With
        
       'Overlying_unit
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Overlying Unit"
            .DataWidth = 0
        End With
        
       'Underlying_unit
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Underlying Unit"
            .DataWidth = 0
        End With
           
       'Comments
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True
            .Locked = Not .Visible
            .AllowSizing = .Visible
            .Caption = "Comments"
            .DataWidth = 0
        End With
        
    End With
    
    
    MaxCol = 12
    
    DataChanged = False
    bInTrans = False
  
    sSql = "SELECT    FormationID, BasinID, DataSourceID, Formation_Name, " _
      & "             Preferred_name, Old_name, AGSO_Id, Currency, Status, " _
      & "             Age_min, Age_max, Parent_unit, Overlying_unit, " _
      & "             Underlying_unit, Comments " _
      & "   From      LU_Formations " _
      & "   WHERE     DataSourceID = " & SqlChar(Cur_DataSource) _
      & "   ORDER BY  BasinID, Formation_Name"
      
    Set rsData = New ADODB.Recordset
        RWEB_Open
    rsData.CursorLocation = adUseClient
    rsData.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsData.Properties("Update Criteria") = adCriteriaKey
    Set rsData.ActiveConnection = Nothing
    If cnRweb.State <> adStateClosed Then
        RWEB_Close
    End If
    
    MaxRow = rsData.RecordCount
    Set rsClone = New ADODB.Recordset
    Set rsClone = rsData
    DataGrid.ReBind
    DataGrid.ApproxCount = MaxRow
    
    
    
    If MaxRow > 0 Then
        rsData.MoveFirst
        DataGrid.Bookmark = MakeBookmark(rsData.AbsolutePosition)
    End If
        
    bAllOK = True
    
    SetupBasinDataCombo
    
    
    
    
exit_sub:
    InitLookup = bAllOK
        RWEB_Close
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitLookup"
    bAllOK = False
    Resume Next 'exit_sub
    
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
    
    
    DataChanged = True
    DoBatchUpdate
    DeleteRow = True
    
    'update parent hole combo
    'SetParentHoleCombo
  
    
    'Calibrate scroll bars based on new dataset size
    'DataGrid.Rebind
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
      
        If (Not rsData.EOF) And (Not rsData.BOF) Then
         rsData.AbsolutePosition = index
         
         If (Not rsData.EOF) And (Not rsData.BOF) Then
         Select Case Col
             Case 0: GetUserData = rsData![Formation_Name]
             Case 1: GetUserData = rsData![Preferred_name]
             Case 2: GetUserData = rsData![Old_name]
             Case 3: GetUserData = rsData![AGSO_Id]
             Case 4: GetUserData = rsData![Currency]
             Case 5: GetUserData = rsData![Status]
             Case 6: GetUserData = rsData![Age_min]
             Case 7: GetUserData = rsData![Age_max]
             Case 8: GetUserData = rsData![Parent_unit]
             Case 9: GetUserData = rsData![Overlying_unit]
             Case 10: GetUserData = rsData![Underlying_unit]
             Case 11: GetUserData = rsData![Comments]
           
             Case Else
                 'this should not have happened!
         End Select
         End If
        End If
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
Dim rsKey As Recordset
Dim sSql As String

    On Error GoTo err_handler

    'On Error Resume Next
    lNewIntKey = 1
    sSql = "SELECT MAX(FormationID) as MaxOfFormationID FROM LU_Formations"
    Set rsKey = New ADODB.Recordset
        RWEB_Open
    rsKey.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsKey.ActiveConnection = Nothing
        RWEB_Close
    If rsKey.RecordCount > 0 And Not IsNull(rsKey.fields("MaxOfFormationID").Value) Then
      lNewIntKey = rsKey.fields("MaxOfFormationID").Value + 1
    End If
    
Function_Start:
    Err.Clear
    
    
    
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


    rsData.fields("FormationID").Value = lNewIntKey
    rsData.fields("DataSourceID").Value = Cur_DataSource
    rsData.fields("BasinID").Value = ThisBasinID
    rsData.Update
    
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
       
        rsData.AbsolutePosition = index
        DataChanged = True
       
        Select Case Col
            Case 0: rsData![Formation_Name] = IIf(Len(Userval) = 0, Null, Userval)
            Case 1: rsData![Preferred_name] = IIf(Len(Userval) = 0, Null, Userval)
            Case 2: rsData![Old_name] = IIf(Len(Userval) = 0, Null, Userval)
            Case 3: rsData![AGSO_Id] = IIf(Len(Userval) = 0, Null, Userval)
            Case 4: rsData![Currency] = IIf(Len(Userval) = 0, Null, Abs(Userval))
            Case 5: rsData![Status] = IIf(Len(Userval) = 0, Null, Userval)
            Case 6: rsData![Age_min] = IIf(Len(Userval) = 0, Null, Userval)
            Case 7: rsData![Age_max] = IIf(Len(Userval) = 0, Null, Userval)
            Case 8: rsData![Parent_unit] = IIf(Len(Userval) = 0, Null, Userval)
            Case 9: rsData![Overlying_unit] = IIf(Len(Userval) = 0, Null, Userval)
            Case 10: rsData![Underlying_unit] = IIf(Len(Userval) = 0, Null, Userval)
            Case 11: rsData![Comments] = IIf(Len(Userval) = 0, Null, Userval)
            
            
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

   On Error GoTo err_handler
  
   rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)
   If rpos > 0 Then
      If IsReferenced() Then
         sMsg = "You are unable to delete this record as it is referenced elsewhere in the system."
         MsgBox sMsg, vbInformation, "Delete Formation"
      Else
         rsData.AbsolutePosition = rpos
         sMsg = "Confirm Delete of Formation " & rsData.fields("Formation_Name").Value & "?"
         If MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Formation Deletion") = vbYes Then
            rsData.Delete
            DataChanged = True
            DoBatchUpdate
            MaxRow = MaxRow - 1
            DataGrid.ReBind
            If MaxRow < rpos And MaxRow > 0 Then
               rsData.MoveLast
               DataGrid.Bookmark = MakeBookmark(rsData.AbsolutePosition)
            Else
               DataGrid.ApproxCount = MaxRow
            End If
         End If
      End If
   End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
    Resume exit_sub
    
End Sub


Private Function IsReferenced() As Boolean
Dim rs As ADODB.Recordset
Dim sSql As String
Dim sKey As String

IsReferenced = False
Exit Function

   On Error GoTo err_handler
   
   sKey = DataGrid.Columns(0).Value
   sSql = "SELECT COUNT(*) FROM Well_Formation_Tops_Table "
   sSql = sSql & " WHERE FormationID = " & sKey
   
   IsReferenced = True

exit_func:
   ReleaseObject rs
   RWEB_Close
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".IsReferenced()"
   Resume exit_func
End Function


Private Sub cboBasin_Click()
  If cboBasin.ListIndex >= 0 Then
    ThisBasinID = cboBasin.ItemData(cboBasin.ListIndex)
    rsData.Filter = "[BasinID]=" & ThisBasinID
    MaxRow = rsData.RecordCount
    DataGrid.ReBind
  End If
  
End Sub

Private Sub cmdSearch_Click()
  Dim ThisBasin As Long
  Dim ThisFormation As Long
  Dim bm As Variant
  Dim i As Long
  
  
  On Error GoTo err_handler
  
  If rsData.RecordCount > 0 Then
    bm = rsData.Bookmark
    rsData.Filter = "Formation_Name LIKE " & SqlChar(UCase(txtFormation) & "%")
    If rsData.RecordCount > 0 Then
      ThisFormation = rsData!FormationID
      If chkAllBasins.Value = 1 Then
        ThisBasinID = rsData!BasinId
        For i = 0 To cboBasin.ListCount - 1
          If cboBasin.ItemData(i) = ThisBasinID Then
            cboBasin.ListIndex = i
            Exit For
          End If
        Next
        rsData.MoveFirst
        rsData.Find "FormationID = " & ThisFormation, 0, adSearchForward, 0
        If Not rsData.EOF Then
          DataGrid.Bookmark = MakeBookmark(rsData.AbsolutePosition)
        End If
      Else
        rsData.Filter = "[BasinID]=" & ThisBasinID
        rsData.MoveFirst
        rsData.Find "FormationID = " & ThisFormation, 0, adSearchForward, 0
        If Not rsData.EOF Then
          DataGrid.Bookmark = MakeBookmark(rsData.AbsolutePosition)
        Else
          MsgBox txtFormation & " not found."
          rsData.Bookmark = bm
        End If
      End If
    Else
      MsgBox txtFormation & " not found."
      rsData.Filter = "[BasinID]=" & ThisBasinID
      rsData.Bookmark = bm
    End If
  End If
  
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdSearch_Click"
    Resume exit_sub
End Sub

Private Sub DataGrid_AfterColUpdate(ByVal ColIndex As Integer)
    
    If (ColIndex = 1) Then  'Basin
        'DataGrid.Columns(5).Value = DataGrid.Columns(ColIndex).Value
    End If
    
    If (ColIndex = 3) Then  'UserSet
        'DataGrid.Columns(6).Value = DataGrid.Columns(ColIndex).Value
    End If
End Sub


Private Sub DataGrid_BeforeDelete(Cancel As Integer)
  Dim sMsg As String
  On Error GoTo err_handler
  
  sMsg = "Confirm Delete of Formation " & rsData.fields("Formation_Name").Value & "?"
  If MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete") <> vbYes Then
    Cancel = True
  End If
  
exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DataGrid_BeforeDelete"
    Resume exit_sub
End Sub

Private Sub DataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)

Dim bFound As Boolean
Dim index As Long

   
  bFound = False

  index = IndexFromBookmark(Bookmark, 0)
  rsClone.AbsolutePosition = index
  
  If index > 0 Then
    rsWellFormation.Filter = "[BasinID]=" & rsClone.fields("BasinID").Value _
      & " and [FormationID]=" & rsClone.fields("FormationID").Value
      
    bFound = rsWellFormation.RecordCount > 0
  
  
    If bFound = True Then
      'CellStyle.Locked = True
      CellStyle.BackColor = NOEDIT_BACKCOLOUR
    End If
  End If
    
End Sub


Private Sub DataGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim rpos As Long
 
  rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)
  
  If rpos > 0 And rpos <> LastRow Then
        
    rsClone.AbsolutePosition = rpos
    On Error Resume Next
    rsWellFormation.Filter = "[BasinID]=" & rsClone.fields("BasinID").Value _
      & " and [FormationID]=" & rsClone.fields("FormationID").Value
    On Error GoTo 0
    'btnDelete.Enabled = rsWellFormation.RecordCount = 0
     
        'Don't allow deletions at all
        btnDelete.Enabled = False 'bWriteOK
        btnDelete.Visible = False
        
        If bAllowDelete Then    'Override from command-line
            btnDelete.Enabled = rsWellFormation.RecordCount = 0
            btnDelete.Visible = True 'btnDelete.Enabled
        End If
     
  End If
  
End Sub

Private Sub Form_Initialize()
    
    MaxRow = 0
End Sub


Private Sub Form_Load()
 
    On Error GoTo err_handler
  
   FontFormControls Me
   
    Me.Height = Screen.Height * 0.75
    Me.Width = Screen.Width * 0.75
    cmdSearch.Enabled = False
  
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

On Error Resume Next
 '   DataGrid.Columns(1).Width = sWidth * 30     'Basin
 '   DataGrid.Columns(3).Width = sWidth * 30     'UserSet
 '   DataGrid.Columns(4).Width = sWidth * 40     'Formation Name

End Sub


Private Sub Form_Terminate()
    'Set mcol_Field = Nothing
    'Set mcol_Reference = Nothing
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



Private Sub DataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    
    If (ColIndex = 1) Or (ColIndex = 3) Or (ColIndex = 4) Then
        If Len(Trim(DataGrid.Columns(ColIndex).Value)) = 0 Then
            MsgBox "This field must not be empty or blank", vbOKOnly, "Input Error"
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
    If KeyAscii = 17 Then
        DataGrid.EditActive = True
    End If
End Sub


Private Sub DataGrid_LostFocus()
      If DataGrid.DataChanged Then DataGrid.Update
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
        rsData.Update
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

'YFC20220307
Private Sub DataGrid_BeforeUpdate(Cancel As Integer)
    Dim i As Integer
    
    If Len(Trim(DataGrid.Columns(0).Value)) = 0 Then
        MsgBox DataGrid.Columns(0).Caption & " must not be empty or blank.", vbOKOnly, "Input Error"
        Cancel = True
    End If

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
        rsData.Update
        DataChanged = True
        DoBatchUpdate
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundWriteData"
    Resume exit_sub
    
End Sub


Private Sub SetupBasinDataCombo()
Dim rsBasin As ADODB.Recordset
Dim sSql As String

    On Error GoTo err_handler
 
    sSql = "SELECT BasinID,Basin_Name " _
        & " FROM LU_Basins " _
        & " WHERE DataSourceID = " & SqlChar(Cur_DataSource) _
        & " ORDER BY Basin_Name"
    Set rsBasin = New ADODB.Recordset
        RWEB_Open
    rsBasin.CursorLocation = adUseClient
    rsBasin.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsBasin.ActiveConnection = Nothing
        RWEB_Close
    
    cboBasin.Clear
    
    Do While Not rsBasin.EOF
      If Not IsNull(rsBasin.fields("BasinID").Value) Then
        cboBasin.AddItem rsBasin.fields("Basin_Name").Value
        cboBasin.ItemData(cboBasin.NewIndex) = rsBasin.fields("BasinID").Value
      End If
      
      rsBasin.MoveNext
      
    Loop
    
    If cboBasin.ListCount > 0 Then
      cboBasin.ListIndex = 0
    End If


exit_sub:
    
    If Not (rsBasin Is Nothing) Then
        Set rsBasin = Nothing
    End If
    
        RWEB_Close
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupBasinDataCombo"
    Resume exit_sub
End Sub





Private Sub txtFormation_Change()
  cmdSearch.Enabled = Len(Trim(txtFormation)) > 0
End Sub
