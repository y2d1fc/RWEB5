VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmToolSpecs 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Maintain Tool Specifications"
   ClientHeight    =   3885
   ClientLeft      =   660
   ClientTop       =   1170
   ClientWidth     =   10395
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3885
   ScaleWidth      =   10395
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   9090
      TabIndex        =   2
      Top             =   3450
      Width           =   1215
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   3450
      Width           =   1215
   End
   Begin VB.Frame frame1 
      Caption         =   "Tool Specifications Maintenance"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   10185
      Begin TrueOleDBGrid80.TDBDropDown DropDown 
         Height          =   2415
         Left            =   720
         TabIndex        =   4
         Top             =   450
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   4260
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Column0"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   2
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=2"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
         Splits.Count    =   1
         AllowRowSizing  =   0   'False
         Appearance      =   0
         BorderStyle     =   1
         ColumnHeaders   =   0   'False
         DataMode        =   0
         DefColWidth     =   0
         Enabled         =   -1  'True
         HeadLines       =   1
         RowDividerStyle =   0
         LayoutName      =   ""
         LayoutFileName  =   ""
         LayoutURL       =   ""
         EmptyRows       =   0   'False
         ListField       =   ""
         DataField       =   ""
         IntegralHeight  =   0   'False
         FetchRowStyle   =   0   'False
         AlternatingRowStyle=   0   'False
         DataMember      =   ""
         ColumnFooters   =   0   'False
         FootLines       =   1
         DeadAreaBackColor=   -2147483643
         ValueTranslate  =   0   'False
         RowDividerColor =   13160660
         RowSubDividerColor=   13160660
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=41,.parent=2,.namedParent=43"
         _StyleDefs(17)  =   "FilterBarStyle:id=44,.parent=1,.namedParent=46"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=42,.parent=41"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=45,.parent=44"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=40,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=37,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=38,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=39,.parent=15"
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
         _StyleDefs(55)  =   "Named:id=43:RecordSelector"
         _StyleDefs(56)  =   ":id=43,.parent=30"
         _StyleDefs(57)  =   "Named:id=46:FilterBar"
         _StyleDefs(58)  =   ":id=46,.parent=29"
      End
      Begin TrueOleDBGrid80.TDBGrid DataGrid 
         Height          =   2865
         Left            =   120
         TabIndex        =   3
         Top             =   270
         Width           =   9945
         _ExtentX        =   17542
         _ExtentY        =   5054
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   13160660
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
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
         RowDividerColor =   13160660
         RowSubDividerColor=   13160660
         DirectionAfterEnter=   1
         DirectionAfterTab=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=37,.parent=2,.namedParent=39"
         _StyleDefs(17)  =   "FilterBarStyle:id=40,.parent=1,.namedParent=42"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=38,.parent=37"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=41,.parent=40"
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
         _StyleDefs(47)  =   "Named:id=39:RecordSelector"
         _StyleDefs(48)  =   ":id=39,.parent=30"
         _StyleDefs(49)  =   "Named:id=42:FilterBar"
         _StyleDefs(50)  =   ":id=42,.parent=29"
      End
   End
End
Attribute VB_Name = "frmToolSpecs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private GridFields As CFields
Private rs_toolspecs As ADODB.Recordset
Private rs_UOM As ADODB.Recordset
Private cu As PDSIUOM.UOM
Private DataChanged As Boolean
Private mvarAddNew As Boolean

Private Sub cmdClose_Click()
Dim bCanClose As Boolean
Dim bInTrans As Boolean

    On Error GoTo err_handler
    
    bCanClose = False
    
    If DataChanged Then
        RWEB_Open
        
        cnRweb.BeginTrans
        bInTrans = True
        
        cnRweb.CommitTrans
        bInTrans = False
        
        DataChanged = False
        
    End If
    bCanClose = True
    
exit_sub:

    RWEB_Close
    If bCanClose = True Then Unload Me
    
    Exit Sub
    
err_handler:
    
    If bInTrans = True Then cnRweb.RollbackTrans
    
    LogError Err.Number, Err.Description, Me.Name & ".cmdClose_Click"
    
    Resume exit_sub
    

End Sub

Private Sub cmdDelete_Click()
Dim sMsg As String
Dim rsTest As ADODB.Recordset
Dim sSql As String
Dim sKey As String
Dim bFound As Boolean
Dim lVar As Long
Dim bCanDelete As Boolean

    On Error Resume Next
    sKey = DataGrid.Columns(0).value
    If IsEmpty(sKey) Then Exit Sub
    If IsNull(sKey) Then Exit Sub
    If Trim$(sKey) = "" Then Exit Sub
    
    On Error GoTo err_handler
    
    bCanDelete = False
    bFound = False
    
    RWEB_Open
    
'    If frmContractorMaster.lstContractorType.SelCount <> 0 Then
'        bFound = True
'    End If
    
    If bFound = False Then
        sSql = "SELECT COUNT(*) FROM LWD_TOOLS WHERE LU_Tool_ID = " & SqlChar(sKey)
        
        Set rsTest = New ADODB.Recordset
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
    End If
    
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
    
'Dim sMsg As String
'Dim rsTest As ADODB.Recordset
'Dim sSql As String
'Dim sKey As String
'Dim objReference As CReference
'Dim bFound As Boolean
'Dim lVar As Long
'Dim bCanDelete As Boolean
'
'    On Error Resume Next
'    sKey = DataGrid.Columns(0).Value
'    If IsEmpty(sKey) Then GoTo CheckColumn1Value 'Exit Sub
'    If IsNull(sKey) Then GoTo CheckColumn1Value ' Exit Sub
'    If Trim$(sKey) = "" Then GoTo CheckColumn1Value ' Exit Sub
'    GoTo ContinueDeleteCheck
'
'CheckColumn1Value:
'    sKey = DataGrid.Columns(1).Value
'    If IsEmpty(sKey) Then Exit Sub
'    If IsNull(sKey) Then Exit Sub
'    If Trim$(sKey) = "" Then Exit Sub
'    GoTo ConfirmDelete
'
'ContinueDeleteCheck:
'
'    On Error GoTo err_handler
'
'    bCanDelete = False
'    bFound = False
'
'    RWEB_Open
'
'    sSql = "SELECT COUNT(*) FROM LWD_TOOLS WHERE LU_Tool_ID = " & SqlChar(sKey)
'    Set rsTest = New ADODB.Recordset
'    rsTest.CursorLocation = adUseClient
'    rsTest.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'    Set rsTest.ActiveConnection = Nothing
'
'    If rsTest.State = adStateOpen Then
'        If rsTest.EOF = False Then
'            bCanDelete = True
'            If rsTest.fields(0).Value <> 0 Then
'                bFound = True
'            End If
'        End If
'    End If
'
'    Set rsTest = Nothing
'
'ConfirmDelete:
'    If bFound = True Then
'        sMsg = "You are unable to delete this record as it is referenced elsewhere in the system."
'        MsgBox sMsg, vbInformation, "Delete"
'    Else
'        sMsg = "Delete Current Record?"
'        If MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete") = vbYes Then
'            DataGrid.Delete
'        End If
'    End If
'
'exit_sub:
'    If Not (rsTest Is Nothing) Then
'        Set rsTest = Nothing
'    End If
'   RWEB_Close
'
'    Exit Sub
'
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".cmdDelete_Click"
'    Resume exit_sub
    
End Sub



Private Sub DataGrid_BeforeUpdate(Cancel As Integer)
    Dim F As CField
    Dim i As Integer
    For i = 1 To GridFields.Count
        Set F = GridFields(i)
        If Not F.AllowBlank And Len(DataGrid.Columns(i - 1).value) = 0 Then
            MsgBox "Please enter a value for " & F.Caption, vbInformation
            Cancel = True
            Exit Sub
            
'         If F.Name <> "ToolSpec_Desc" Then
'            MsgBox "Please enter a value for " & F.Caption, vbInformation
'            Cancel = True
'            Exit Sub
'         Else
'            'Set default to SPACE
'            DataGrid.Columns(i - 1).Value = " " 'DataGrid.Columns(2).CellText(DataGrid.RowBookmark(DataGrid.row))
'         End If
        End If
    Next i

End Sub

Private Sub DataGrid_ButtonClick(ByVal ColIndex As Integer)
    Dim rpos As Long
    
    rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)

End Sub

Private Sub DataGrid_ComboSelect(ByVal ColIndex As Integer)
    DataGrid.RefetchCol
End Sub

Private Sub DataGrid_Error(ByVal DataError As Integer, Response As Integer)
    If DataError = 16389 Or DataError = 3662 Or DataError = 3617 Then
        Response = 0  'data error generated by cancel delete
    Else
        MsgBox "Error from True DBGrid: " & DataGrid.ErrorText
        Response = 0
    End If

End Sub


Private Sub DataGrid_LostFocus()
    If DataGrid.DataChanged Then
On Error Resume Next
        DataGrid.Update
    End If
End Sub

Private Sub DataGrid_UnboundAddData(ByVal RowBuf As TrueOleDBGrid80.RowBuffer, NewRowBookmark As Variant)
    ' UnboundAddData is fired when the user adds a new
    ' row of data to an unbound grid to alert your
    ' application that it must add a new row of data to
    ' its unbound dataset.  This event will NOT be fired
    ' if the grid's AllowAddNew property is set to False.
    
    ' Assume that a function StoreUserData(bookmark, col,
    ' value) takes a row bookmark, a column index, and a
    ' variant with the appropriate data to be stored in an
    ' array or database.  The function returns True if the
    ' data is acceptable and can be stored, False otherwise.
    
    ' First, get a bookmark for the new row.  Do this with
    ' a function, GetNewBookmark.  This function allocates
    ' a new row of data in the storage medium (array or
    ' database), and returns a variant containing a
    ' bookmark for the added row.
        
    Dim NewVal As Variant
    Dim i As Integer
    Dim non_null As Integer
    
    On Error GoTo err_handler
    
'   Create a new row in the array and get a bookmark for
'   the new row
    NewRowBookmark = GetNewBookmark()

'   Loop over all the columns of the row, storing
'   non-Null values
    For i = 0 To RowBuf.ColumnCount - 1
        ' Note that since only one row of data may be
        ' added at a time, the first index of the row
        ' buffer Value array is always 0.
       NewVal = RowBuf.value(0, i)
       If IsNull(NewVal) Then
            ' The row buffer does not contain a value for
            ' this column.  A default value should be set.
            ' A convenient value is the default value for
            ' the column.
            'NewVal = dbgPressures.Columns(i).DefaultValue
       Else
      '   Now store the new values.
          If Not StoreUserData(NewRowBookmark, i, NewVal) Then
          ' Storage of the data has failed.  Delete the
          ' added row using a function, DeleteRow, which
          ' takes a bookmark as an argument.  Also,
          ' indicate that the update has failed by setting
          ' RowCount to 0.
            DeleteRow NewRowBookmark
            RowBuf.RowCount = 0
            Exit Sub          ' It failed, so exit the event.
          End If
       End If
    Next i
  
    rs_toolspecs.Update
    rs_UOM.Update
    
    DataChanged = True
    DoUpdateBatch

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundAddData"
  Resume exit_sub
  

End Sub

Private Sub DoUpdateBatch()

    On Error GoTo err_handler

    If DataChanged Then
        RWEB_Open
        Set rs_toolspecs.ActiveConnection = cnRweb
        rs_toolspecs.UpdateBatch
        Set rs_toolspecs.ActiveConnection = Nothing
        RWEB_Close
    End If

   DataChanged = False
exit_sub:
   
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DoUpdateBatch"
    Err.Clear
    Unload Me
  
End Sub

Private Function DeleteRow(Bookmark As Variant) As Boolean
    ' DeleteRow is called to logically delete a record
    ' (row) from the array.  The row to be deleted is
    ' given by the Bookmark parameter.
    Dim lErr As Long
    Dim sErr As String

    On Error GoTo err_handler

    Dim i As Long, index As Long
    Dim j As Integer

    ' Figure out which row index the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow = False
        Exit Function
    End If
    
    
    rs_toolspecs.AbsolutePosition = index
    rs_UOM.AbsolutePosition = index
    
    rs_toolspecs.Delete
    rs_UOM.Delete
    
    DataChanged = True
    DoUpdateBatch

    DeleteRow = True
    
    ' Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
    
    ' Calibrate scroll bars based on new dataset size
    DataGrid.ApproxCount = MaxRow
    
exit_function:
    Set rs_toolspecs.ActiveConnection = Nothing
    Exit Function
  
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    LogError lErr, sErr, Me.Name & ".DeleteRow"
    Resume exit_function
  
End Function

Private Function StoreUserData(Bookmark As Variant, _
        Col As Integer, Userval As Variant) As Boolean
    ' StoreUserData is called from UnboundWriteData to
    ' write the newly changed information in the grid to
    ' the array.  This function is called once for each
    ' field that needs to be stored.  The grid cell that
    ' this function is called to store is referenced in
    ' the same way as in GetUserData.

    Dim index As Long
    Dim X As Variant
    Dim fNAME As String
    
    On Error GoTo err_handler
    
    ' Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or _
        Col >= MaxCol Then
        ' Cell position is invalid, so just return null to indicate failure
        StoreUserData = False
    Else
        'When get new bookmark set mvarAddNew then reset after going into AddNew mode on rs.
        If mvarAddNew Then
            'Go into Addnew mode on recordsets
            rs_toolspecs.AddNew
            rs_UOM.AddNew
            
            rs_toolspecs.fields("ToolSpec_ID").value = CreateGUID
            rs_UOM.fields("ToolSpec_ID").value = rs_toolspecs.fields("ToolSpec_ID").value

            mvarAddNew = False
        End If
        
        rs_toolspecs.AbsolutePosition = index
        rs_UOM.AbsolutePosition = index
       
        'If a conversion field then Store changed data in rs as well
        If GridFields(Col + 1).Properties And C_PROPERTY_UOM Then
            
            X = Userval
            If Len(Userval) = 0 Then
                rs_toolspecs.fields(GridFields(Col + 1).Name).value = Null
                rs_UOM.fields(GridFields(Col + 1).Name).value = Null
            Else
                rs_toolspecs.fields(GridFields(Col + 1).Name).value = cu.storeY(rs_toolspecs.fields(GridFields(Col + 1).Name).Properties("BASETABLENAME").value, CStr(GridFields(Col + 1).Name), X)
                rs_UOM.fields(GridFields(Col + 1).Name).value = Userval
            End If
        
        Else
            
            rs_toolspecs.fields(GridFields(Col + 1).Name).value = IIf(Len(Userval) = 0, Null, Userval)
        
        End If
    
        StoreUserData = True
       
    End If
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".StoreUserData"
    Resume Next 'exit_function
      
End Function

Private Sub DataGrid_UnboundDeleteRow(Bookmark As Variant)
    ' UnboundDeleteRow is fired when the user deletes an
    ' existing row in the Unbound grid.  This event alerts
    ' the user that the program must delete the row
    ' specified by the Bookmark parameter from the dataset.
    ' Here, an auxiliary function (DeleteRow) is used to do
    ' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null
End Sub

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    
    Dim index As Long
    Dim savebm As Variant
    Dim X As Variant
    Dim fld As ADODB.Field
    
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
        savebm = rs_toolspecs.Bookmark
        On Error GoTo err_handler
        
        rs_toolspecs.AbsolutePosition = index
        rs_UOM.AbsolutePosition = index
        
        'If a conversion field then use rs to get data
        If GridFields(Col + 1).Properties And C_PROPERTY_UOM Then
            GetUserData = GetFormattedValue(rs_UOM.fields(GridFields(Col + 1).Name))
        Else
            GetUserData = GetFormattedValue(rs_toolspecs.fields(GridFields(Col + 1).Name))
        End If

        On Error Resume Next
        rs_toolspecs.Bookmark = savebm
        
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


Private Sub DataGrid_UnboundReadDataEx(ByVal RowBuf As TrueOleDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
        Bookmark = GetRelativeBookmark(StartLocation, _
                   OffSet + i)
    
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
    If NewPosition >= 0 Then ApproximatePosition = NewPosition
    DataGrid.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundReadDataEx"
  Resume exit_sub


End Sub

Private Sub DataGrid_UnboundWriteData(ByVal RowBuf As TrueOleDBGrid80.RowBuffer, WriteLocation As Variant)
    ' UnboundWriteData event is fired when the user
    ' modifies an existing row within an unbound grid and
    ' attempts to commit the changes by moving to another
    ' row or calling the Update method of the grid.  This
    ' notifies the program that data has changed in the
    ' grid and it needs to be stored in the data source.
    
    ' RowBuf is the row buffer from which you retrieve the
    ' data to be stored in the data source.  Since only
    ' one row can be updated at a time, RowBuf.RowCount
    ' always equals 1.  If a particular column in the row
    ' has not been changed, its element in the RowBuf.Value
    ' array will be null.
    
    ' WriteLocation is a bookmark that identifies the row
    ' to be updated.
    
    ' Assume that a function StoreUserData(bookmark, col,
    ' value) takes a row bookmark, a column index, and a
    ' variant with the appropriate data to be stored in
    ' an array or database.  The function returns True if
    ' the data is acceptable and can be stored, False
    ' otherwise.
    
    Dim i As Integer
    Dim iColsUpdated As Integer
    Dim oStyle As TrueOleDBGrid80.Style
    
    On Error GoTo err_handler
    
    ' Loop over all the columns of the row, storing
    ' all values
    iColsUpdated = 0
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.value(0, i)) Then
            If Not StoreUserData(WriteLocation, i, _
                RowBuf.value(0, i)) _
            Then
                ' Tell the grid the update failed, so exit the event.
                RowBuf.RowCount = 0
                Exit Sub
            Else
                iColsUpdated = iColsUpdated + 1
            End If
        End If
    Next i
    
    If iColsUpdated > 0 Then
        rs_toolspecs.Update
        rs_UOM.Update
        DataChanged = True
        
        DoUpdateBatch
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundWriteData"
  Exit Sub
      

End Sub

Private Function GetNewBookmark() As Variant

    ' GetNewBookmark is called when we need to create a
    ' bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler

    ' Since the grid row index of the last record is
    ' (MaxRow), the next available index for the row
    ' to be added is (MaxRow+1), so create a bookmark for
    ' the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_Start)
    
    ' Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
    
    ' Calibrate the scroll bars based on the new dataset
    ' size.
    mvarAddNew = True
    DataGrid.ApproxCount = MaxRow
    DataChanged = True
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"
    Resume exit_function
      
End Function

Private Sub DropDown_DropDownOpen()
    DropDown.SelectedItem = DataGrid.Columns(0).value
End Sub

Private Sub Form_Activate()
    If rs_toolspecs.AbsolutePosition >= abs_Start Then
        DataGrid.Bookmark = MakeBookmark(rs_toolspecs.AbsolutePosition)
        DataGrid.ReBind
    End If
End Sub

Private Sub Form_Initialize()
    DataChanged = False
End Sub

Private Sub Form_Load()
    
   FontFormControls Me
   
    Set cu = New PDSIUOM.UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    
    LoadToolSpecInfo
    
    With DataGrid
        .HeadLines = 1
        .HeadingStyle.BackColor = vb3DFace
        .HeadingStyle.Font.Bold = False

        .AllowColMove = False
        
        'Setup read-write security
        .AllowAddNew = bWriteOK
        .AllowDelete = False ' bWriteOK
        
        'Don't allow deletions at all
        cmdDelete.Enabled = False 'bWriteOK
        cmdDelete.Visible = False
        
        If bAllowDelete Then    'Override from command-line
            cmdDelete.Enabled = True
            cmdDelete.Visible = True
        End If
        
        .AllowUpdate = bWriteOK
    End With
End Sub

Private Sub LoadToolSpecInfo()
    Dim i As Integer
    Dim sSql As String
    Dim tmpSQL As String
    Dim sCap As String
    Dim X As Variant
    Dim F As CField
    Dim fld As ADODB.Field
    
    On Error GoTo err_handler

    While DataGrid.Columns.Count > 0
        DataGrid.Columns.Remove 0
    Wend

    'Set up Fields collection
    Set GridFields = New CFields
    
    sSql = "SELECT A.ToolSpec_ID, A.ToolMeasType_ID, A.ServiceCo_ID, A.ToolMnemonic_Id, A.ToolSpec_Desc," _
    & " A.InsideDiameter, A.OutsideDiameter, A.Length, A.Weight, A.MaxTemp, MaxPress " _
    & " FROM LU_LWD_TOOL_SPECS A inner join LU_MasterContractors B on A.ServiceCo_ID = B.ContractorID " _
    & " inner join LU_LWD_TOOL_MEASTYPES C on A.ToolMeasType_ID = C.ToolMeasType_ID " _
    & " inner join LU_LWD_TOOL_MNEMONICS D on A.ToolMnemonic_ID = D.ToolMnemonic_ID ORDER BY  B.ContractorName, C.ToolMeasType_Desc, D.ToolMnemonic" _
    
    'Add new fields to grid fields collection
    GridFields.Add "ServiceCo_ID", 0, 2, "Service Co.", "SELECT ContractorID, ContractorName FROM LU_MasterContractors Order By ContractorName", , , False, , C_PROPERTY_SQL, 2500
    GridFields.Add "ToolMeasType_ID", 1, 1, "Meas. Type", "SELECT ToolMeasType_ID, ToolMeasType_Desc FROM LU_LWD_TOOL_MEASTYPES Order By ToolMeasType_Desc", , , False, , C_PROPERTY_SQL
    GridFields.Add "ToolMnemonic_Id", 2, 3, "Mnemonic", "SELECT ToolMnemonic_ID, ToolMnemonic FROM LU_LWD_TOOL_MNEMONICS order By ToolMnemonic", , , False, , C_PROPERTY_SQL
    GridFields.Add "ToolSpec_Desc", 3, 4, "Spec. Description", , , , False, , C_PROPERTY_NONE, 2500
    GridFields.Add "InsideDiameter", 4, 5, "ID (x)", , , , , , C_PROPERTY_UOM
    GridFields.Add "OutsideDiameter", 5, 6, "OD (x)", , , , , , C_PROPERTY_UOM
    GridFields.Add "Length", 6, 7, "Length (x)", , , , , , C_PROPERTY_UOM
    GridFields.Add "Weight", 7, 8, "Weight (x)", , , , , , C_PROPERTY_UOM
    GridFields.Add "MaxTemp", 8, 9, "Max. Temp (x)", , , , , , C_PROPERTY_UOM
    GridFields.Add "MaxPress", 9, 10, "Max Press. (x)", , , , , , C_PROPERTY_UOM

    'Build up recordsets
    Set rs_toolspecs = Nothing
    Set rs_toolspecs = New ADODB.Recordset
    rs_toolspecs.CursorLocation = adUseClient
    RWEB_Open
    rs_toolspecs.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_toolspecs.ActiveConnection = Nothing
    RWEB_Close
            
    SetupGridColumns DataGrid.Columns, GridFields, rs_toolspecs, Nothing, Nothing, cu
            
    'UOM clone  - for displaying initial values in grid only
    Set rs_UOM = New ADODB.Recordset
    RWEB_Open
    rs_UOM.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_UOM.ActiveConnection = Nothing
    RWEB_Close

    'Go through UOM recordset and convert all necessary data
    While Not rs_UOM.EOF
        For Each F In GridFields
            If F.Properties And C_PROPERTY_UOM Then
                Set fld = rs_UOM.fields(F.Name)
                rs_UOM.fields(F.Name).value = cu.getX(fld.Properties("BASETABLENAME").value, fld.Name, fld.value)
            End If
        Next
        rs_UOM.MoveNext
    Wend
    
    If Not rs_toolspecs.BOF Then rs_toolspecs.MoveFirst
    If Not rs_UOM.BOF Then rs_UOM.MoveFirst
    
    MaxRow = rs_toolspecs.RecordCount
    MaxCol = GridFields.Count
    
    DataGrid.ApproxCount = MaxRow
    DataGrid.ReBind
    
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadToolSpecInfo"
    Resume exit_sub
    
End Sub


Private Sub Form_Terminate()
    Set cu = Nothing

End Sub
