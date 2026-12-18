VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmContractorMaster 
   Caption         =   "Maintain Contractors"
   ClientHeight    =   6975
   ClientLeft      =   1035
   ClientTop       =   1740
   ClientWidth     =   11580
   HelpContextID   =   58
   Icon            =   "frmContractorMaster.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6975
   ScaleWidth      =   11580
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   6390
      Width           =   1215
   End
   Begin VB.ListBox lstContractorType 
      Height          =   6135
      Left            =   8910
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   120
      Width           =   2565
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   10260
      TabIndex        =   0
      Top             =   6450
      Width           =   1215
   End
   Begin TrueDBGrid80.TDBGrid DataGrid 
      Height          =   6135
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   8685
      _ExtentX        =   15319
      _ExtentY        =   10821
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "ID"
      Columns(0).DataField=   ""
      Columns(0).EditMask=   ">&&&&&&&&&&"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "DataSource"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Name"
      Columns(2).DataField=   ""
      Columns(2).DefaultValue=   "Main"
      Columns(2).DefaultValue.vt=   8
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Address 1"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Address 2"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Address 3"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "State"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Country"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Post Code"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Comments"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   10
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   953
      Splits(0).ScrollBars=   3
      Splits(0).DividerColor=   15790320
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=10"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=450"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=370"
      Splits(0)._ColumnProps(4)=   "Column(0).AllowSizing=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8704"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=476"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=397"
      Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(11)=   "Column(2).Width=3916"
      Splits(0)._ColumnProps(12)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(13)=   "Column(2)._WidthInPix=3836"
      Splits(0)._ColumnProps(14)=   "Column(2).AllowSizing=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._ColStyle=512"
      Splits(0)._ColumnProps(16)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(17)=   "Column(3).Width=3334"
      Splits(0)._ColumnProps(18)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(3)._WidthInPix=3254"
      Splits(0)._ColumnProps(20)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(21)=   "Column(4).Width=3228"
      Splits(0)._ColumnProps(22)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(23)=   "Column(4)._WidthInPix=3149"
      Splits(0)._ColumnProps(24)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(25)=   "Column(5).Width=3334"
      Splits(0)._ColumnProps(26)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(5)._WidthInPix=3254"
      Splits(0)._ColumnProps(28)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(29)=   "Column(6).Width=1588"
      Splits(0)._ColumnProps(30)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(6)._WidthInPix=1508"
      Splits(0)._ColumnProps(32)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(33)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(34)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(36)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(37)=   "Column(8).Width=1720"
      Splits(0)._ColumnProps(38)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(8)._WidthInPix=1640"
      Splits(0)._ColumnProps(40)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(41)=   "Column(9).Width=5662"
      Splits(0)._ColumnProps(42)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(43)=   "Column(9)._WidthInPix=5583"
      Splits(0)._ColumnProps(44)=   "Column(9).Order=10"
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
      HeadLines       =   3
      FootLines       =   1
      TabAction       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   -2147483633
      RowDividerColor =   15790320
      RowSubDividerColor=   15790320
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
      _StyleDefs(16)  =   "RecordSelectorStyle:id=105,.parent=2,.namedParent=107"
      _StyleDefs(17)  =   "FilterBarStyle:id=108,.parent=1,.namedParent=110"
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
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=106,.parent=105"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=109,.parent=108"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11,.alignment=0,.locked=-1"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12,.alignment=2"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13,.alignment=3"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=64,.parent=11"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=61,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=62,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=63,.parent=15"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=60,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=57,.parent=12,.alignment=2"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=58,.parent=13,.alignment=3"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=59,.parent=15"
      _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=92,.parent=11"
      _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=89,.parent=12"
      _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=90,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=91,.parent=15"
      _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=104,.parent=11"
      _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=101,.parent=12"
      _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=102,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=103,.parent=15"
      _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=96,.parent=11"
      _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=93,.parent=12"
      _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=94,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=95,.parent=15"
      _StyleDefs(54)  =   "Splits(0).Columns(6).Style:id=76,.parent=11"
      _StyleDefs(55)  =   "Splits(0).Columns(6).HeadingStyle:id=73,.parent=12"
      _StyleDefs(56)  =   "Splits(0).Columns(6).FooterStyle:id=74,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(6).EditorStyle:id=75,.parent=15"
      _StyleDefs(58)  =   "Splits(0).Columns(7).Style:id=80,.parent=11"
      _StyleDefs(59)  =   "Splits(0).Columns(7).HeadingStyle:id=77,.parent=12"
      _StyleDefs(60)  =   "Splits(0).Columns(7).FooterStyle:id=78,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(7).EditorStyle:id=79,.parent=15"
      _StyleDefs(62)  =   "Splits(0).Columns(8).Style:id=72,.parent=11"
      _StyleDefs(63)  =   "Splits(0).Columns(8).HeadingStyle:id=69,.parent=12"
      _StyleDefs(64)  =   "Splits(0).Columns(8).FooterStyle:id=70,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(8).EditorStyle:id=71,.parent=15"
      _StyleDefs(66)  =   "Splits(0).Columns(9).Style:id=68,.parent=11"
      _StyleDefs(67)  =   "Splits(0).Columns(9).HeadingStyle:id=65,.parent=12"
      _StyleDefs(68)  =   "Splits(0).Columns(9).FooterStyle:id=66,.parent=13"
      _StyleDefs(69)  =   "Splits(0).Columns(9).EditorStyle:id=67,.parent=15"
      _StyleDefs(70)  =   "Named:id=29:Normal"
      _StyleDefs(71)  =   ":id=29,.parent=0"
      _StyleDefs(72)  =   "Named:id=30:Heading"
      _StyleDefs(73)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(74)  =   ":id=30,.wraptext=-1"
      _StyleDefs(75)  =   "Named:id=31:Footing"
      _StyleDefs(76)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(77)  =   "Named:id=32:Selected"
      _StyleDefs(78)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(79)  =   "Named:id=33:Caption"
      _StyleDefs(80)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(81)  =   "Named:id=34:HighlightRow"
      _StyleDefs(82)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(83)  =   "Named:id=35:EvenRow"
      _StyleDefs(84)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(85)  =   "Named:id=36:OddRow"
      _StyleDefs(86)  =   ":id=36,.parent=29"
      _StyleDefs(87)  =   "Named:id=107:RecordSelector"
      _StyleDefs(88)  =   ":id=107,.parent=30"
      _StyleDefs(89)  =   "Named:id=110:FilterBar"
      _StyleDefs(90)  =   ":id=110,.parent=29"
   End
End
Attribute VB_Name = "frmContractorMaster"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Enum AA
    colContractorID = 0
    colDataSourceID
    colContractorName
    colAddress1
    colAddress2
    colAddress3
    colState
    colCountry
    colPostCode
    colComments
End Enum

Private rsContract As ADODB.Recordset
Private rsContractType As ADODB.Recordset

Private ThisModule As String
Private DataChanged As Boolean

Private NewContractorID As String
Private lCurrentRow As Long
Private sDeleteID As String

Dim ArrCTL_LinkID() As String
Private bReading As Boolean

'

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
      
    rsContract.AbsolutePosition = index
    
    rsContract.Delete
    
    DeleteRow = True
    DataChanged = True
    
    'update parent hole combo
    'SetParentHoleCombo
  
    
    'Calibrate scroll bars based on new dataset size
    DataGrid.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    ThisModule = Me.Name & ".DeleteRow"
    LogError Err.Number, Err.Description, ThisModule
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
        bm = rsContract.Bookmark
        On Error GoTo err_handler
        
        rsContract.AbsolutePosition = index
     
        Select Case Col
            Case colContractorID: GetUserData = rsContract![ContractorID]
            'Case colDataSourceID: GetUserData = rsContract![DataSourceID]
            Case colContractorName: GetUserData = rsContract![contractorName]
            Case colAddress1: GetUserData = rsContract![Address1]
            Case colAddress2: GetUserData = rsContract![Address2]
            Case colAddress3: GetUserData = rsContract![Address3]
            Case colState: GetUserData = rsContract![State]
            Case colCountry: GetUserData = rsContract![Country]
            Case colPostCode: GetUserData = rsContract![PostCode]
            Case colComments: GetUserData = rsContract![Comments]
            
            Case Else
                'this should not have happened!
        End Select
        
        On Error Resume Next
        rsContract.Bookmark = bm
        
    End If
    
exit_function:
    Exit Function
  
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      ThisModule = Me.Name & ".GetUserData"
      LogError Err.Number, Err.Description, ThisModule
   End If
   Resume exit_function

End Function


Private Function GetNewBookmark() As Variant
'GetNewBookmark is called when we need to create a
'bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler

    'Since the grid row index of the last record is
    '(MaxRow), the next available index for the row
    'to be added is (MaxRow+1), so create a bookmark for
    'the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_Start)
    
    'Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
  
    'Add a new row to the dataset
    
    rsContract.AddNew
 
    On Error Resume Next  'next statement sometimes fires a spurious FieldChangeCompleteError

retry:
    NewContractorID = CreateGUID
    rsContract![ContractorID] = NewContractorID
    If Err.Number = -2147217887 Then
        'in FieldChangeCompleteError event adStatus argument is set to
        'adStatusErrorsOcurred, yet pError object is not set!
        'try again with a new guid
        Err.Clear
        GoTo retry
    End If
    
    On Error GoTo err_handler
    'rsContract!DataSourceID = Cur_DataSource
    rsContract.Update
    
    
    '
    'Calibrate the scroll bars based on the new dataset
    'size.
    DataGrid.ApproxCount = MaxRow
    
    Call ShowContractorTypes
    
exit_function:
    Exit Function
    
err_handler:
    ThisModule = Me.Name & ".GetNewBookmark"
    LogError Err.Number, Err.Description, ThisModule
    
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
    
    On Error GoTo err_handler
    
    'Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null
        ' to indicate failure
        StoreUserData = False
    Else
       
       rsContract.AbsolutePosition = index
  '    rsSideTrack.Edit
       DataChanged = True
       Select Case Col
            Case colContractorID: rsContract![ContractorID] = IIf(Len(Userval) = 0, Null, Userval)
            'Case colDataSourceID: rsContract![DataSourceID] = IIf(Len(Userval) = 0, Null, Userval)
            Case colContractorName: rsContract![contractorName] = IIf(Len(Userval) = 0, Null, Userval)
            Case colAddress1: rsContract![Address1] = IIf(Len(Userval) = 0, Null, Userval)
            Case colAddress2: rsContract![Address2] = IIf(Len(Userval) = 0, Null, Userval)
            Case colAddress3: rsContract![Address3] = IIf(Len(Userval) = 0, Null, Userval)
            Case colState: rsContract![State] = IIf(Len(Userval) = 0, Null, Userval)
            Case colCountry: rsContract![Country] = IIf(Len(Userval) = 0, Null, Userval)
            Case colPostCode: rsContract![PostCode] = IIf(Len(Userval) = 0, Null, Userval)
            Case colComments: rsContract![Comments] = IIf(Len(Userval) = 0, Null, Userval)
            
            Case Else
            ' this should not have happened!
        End Select
    
       
        StoreUserData = True
        'If Col = 1 Then SetParentHoleCombo
       
    End If
    
exit_function:
    Exit Function
    
err_handler:
    ThisModule = Me.Name & ".StoreUserData"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_function
    
End Function


Private Sub SaveChanges()
Dim lVar As Long
Dim sSql As String
Dim bStartedTrans As Boolean

    On Error GoTo err_handler
    
    If DataChanged Then
        RWEB_Open

        cnRweb.BeginTrans
        bStartedTrans = True
        
        rsContract.ActiveConnection = cnRweb
        rsContract.UpdateBatch
        Set rsContract.ActiveConnection = Nothing
        
        With rsContractType
            
            lVar = 0
            .MoveFirst
            
            Do While lVar < lstContractorType.ListCount
                 
                If lstContractorType.Selected(lVar) = True Then
                    If IsNull(!ContractorTypeLinkID) Then
                        'sSQL = "INSERT INTO LU_ContractorTypeLink (ContractorTypeLinkID,DataSourceID,ContractorTypeID,ContractorID) "
                        sSql = "INSERT INTO LU_ContractorTypeLink (ContractorTypeLinkID,ContractorTypeID,ContractorID) "
                        sSql = sSql & " VALUES ("
                        sSql = sSql & " " & SqlGUID(CreateGUID)         'ContractorTypeLinkID
                        'sSQL = sSQL & "," & SqlGUID(Cur_DataSource)     'DataSourceID
                        sSql = sSql & "," & SqlGUID(!ContractorTypeID)  'ContractorTypeID
                        sSql = sSql & "," & SqlGUID(rsContract!ContractorID)    'ContractorID
                        sSql = sSql & ")"
                        cnRweb.Execute sSql
                    End If
                Else
                    If Not IsNull(!ContractorTypeLinkID) Then
                        sSql = "DELETE FROM LU_ContractorTypeLink "
                        sSql = sSql & " WHERE ContractorTypeLinkID = " & SqlChar(!ContractorTypeLinkID)
                        cnRweb.Execute sSql
                    End If
                End If
                
                .MoveNext
                lVar = lVar + 1
            Loop
            
        End With
        
    
        cnRweb.CommitTrans
    End If
    
    
    
exit_sub:
   RWEB_Close

    DataChanged = False
    Exit Sub
    
err_handler:
    If bStartedTrans Then
        cnRweb.RollbackTrans
    End If
    ThisModule = Me.Name & ".SaveChanges"
    
    If cnRweb.Errors.Count > 0 Then
        If cnRweb.Errors(0).SQLState = "23000" Then
            MsgBox "The changes you have requested have not been made as they would invalidate the integrity of the database.", vbInformation
            Resume exit_sub
            Exit Sub
        End If
    End If
    
    LogError Err.Number, Err.Description, ThisModule
    
    
    Resume exit_sub

End Sub


Private Sub btnClose_Click()
        
    SaveChanges
    
    Unload Me

End Sub


Private Sub btnDelete_Click()
Dim sMsg As String
Dim rsTest As ADODB.Recordset
Dim sSql As String
Dim sKey As String
Dim bFound As Boolean
Dim lVar As Long
Dim bCanDelete As Boolean

    On Error Resume Next
    sKey = DataGrid.Columns(0).Value
    If IsEmpty(sKey) Then Exit Sub
    If IsNull(sKey) Then Exit Sub
    If Trim$(sKey) = "" Then Exit Sub
    
    On Error GoTo err_handler
    
    bCanDelete = False
    bFound = False
    
    RWEB_Open
    
    'sSQL = "SELECT COUNT(*) FROM LU_contractorTypeLink " _
        & " WHERE ContractorID = " & SqlChar(sKey)
    
    'Set rsTest = New ADODB.Recordset
    'rsTest.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    'Set rsTest.ActiveConnection = Nothing
    '
    'If rsTest.State = adStateOpen Then
    '    If rsTest.EOF = False Then
    '        bCanDelete = True
    '        If rsTest.Fields(0).Value <> 0 Then
    '            bFound = True
    '        End If
    '    End If
    'End If
    'If Not (rsTest Is Nothing) Then
    '    Set rsTest = Nothing
    'End If
    If frmContractorMaster.lstContractorType.SelCount <> 0 Then
        bFound = True
    End If
    
    If bFound = False Then
        sSql = "SELECT COUNT(*) FROM People " _
            & " WHERE ContractorID = " & SqlChar(sKey)
        
        Set rsTest = New ADODB.Recordset
        rsTest.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsTest.ActiveConnection = Nothing
        
        If rsTest.State = adStateOpen Then
            If rsTest.EOF = False Then
                bCanDelete = True
                If rsTest.fields(0).Value <> 0 Then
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
    
End Sub


Private Sub DataGrid_AfterDelete()
Dim sSql As String
Dim rpos As Long

'        Rweb_Open
'
'    sSQL = "DELETE FROM LU_ContractorTypeLink WHERE ContractorID = " & SqlChar(sDeleteID)
'    cnRweb.Execute sSQL''
'
'    rsContract.ActiveConnection = cnRweb
'    rsContract.UpdateBatch
'    Set rsContract.ActiveConnection = Nothing
'
'    'cnRweb.CommitTrans
'
'    DataChanged = False
'
'    rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)
'    If rpos >= abs_Start Then
'        rsContract.AbsolutePosition = rpos
'        Call ShowContractorTypes
'    End If
    
End Sub


Private Sub DataGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim rpos As Long
Dim sSql As String

    On Error GoTo err_handler

    rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)
    
    If rpos = lCurrentRow Or (DataGrid.AddNewMode = dbgAddNewCurrent) Or (DataGrid.AddNewMode = dbgAddNewPending) Then
        Call SaveChanges
        If DataGrid.AddNewMode = dbgAddNewCurrent Then
            lstContractorType.Clear
            lCurrentRow = -1
        End If
        If DataGrid.AddNewMode = dbgAddNewPending Then
            lstContractorType.Clear
            lCurrentRow = rpos
        End If
        Exit Sub
    End If

    Call SaveChanges
    
    lCurrentRow = rpos
    
    If rpos >= abs_Start Then
        rsContract.AbsolutePosition = rpos
        Call ShowContractorTypes
    End If
    
exit_sub:
    Exit Sub

err_handler:
    ThisModule = Me.Name & ".DataGrid_RowColChange"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub ShowContractorTypes()
Dim sSql As String
Dim nMaxArr As Long

    bReading = True
    
    nMaxArr = 0
    ReDim ArrCTL_LinkID(2, nMaxArr)
    
   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
      sSql = " SELECT CT.ContractorTypeID, CT.ContractorType, CTL.ContractorTypeLinkID, " _
          & "     CTL.ContractorTypeID LinkContractorTypeID, CTL.ContractorID LinkContractorID " _
          & " FROM LU_ContractorTypes CT LEFT JOIN LU_ContractorTypeLink CTL ON CT.ContractorTypeID = CTL.ContractorTypeID "
          '& "    AND CT.DataSourceID = CTL.DataSourceID"
      sSql = sSql & "    AND ( CTL.ContractorID = " & SqlChar(rsContract!ContractorID) & " OR CTL.ContractorID IS NULL )"
          '& " WHERE CT.DataSourceID = " & SqlChar(Cur_DataSource)
      sSql = sSql & " ORDER BY CT.ContractorType  "
   Else
      sSql = " SELECT CT.ContractorTypeID, CT.ContractorType, CTL.ContractorTypeLinkID, " _
          & "     CTL.ContractorTypeID AS LinkContractorTypeID, CTL.ContractorID AS LinkContractorID " _
          & " FROM LU_ContractorTypes CT LEFT JOIN LU_ContractorTypeLink CTL ON CT.ContractorTypeID = CTL.ContractorTypeID "
          '& "    AND CT.DataSourceID = CTL.DataSourceID"
      sSql = sSql & "    WHERE ( CTL.ContractorID = " & SqlChar(rsContract!ContractorID) & " OR CTL.ContractorID IS NULL )"
          '& " WHERE CT.DataSourceID = " & SqlChar(Cur_DataSource)
      sSql = sSql & " ORDER BY CT.ContractorType  "
   End If
   
    RWEB_Open
    If Not (rsContractType Is Nothing) Then
        Set rsContractType = Nothing
    End If
    Set rsContractType = New ADODB.Recordset
    rsContractType.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsContractType.ActiveConnection = Nothing
   RWEB_Close
    
    lstContractorType.Clear
    Do While Not rsContractType.EOF
        lstContractorType.AddItem rsContractType!ContractorType
        lstContractorType.ItemData(lstContractorType.NewIndex) = rsContractType.AbsolutePosition
        
        If Not IsNull(rsContractType!LinkContractorID) Then
            lstContractorType.Selected(lstContractorType.NewIndex) = True
        End If
        
        If Not IsNull(rsContractType!ContractorTypeLinkID) Then
            nMaxArr = nMaxArr + 1
            ReDim Preserve ArrCTL_LinkID(2, nMaxArr)
            ArrCTL_LinkID(1, nMaxArr) = CStr(lstContractorType.NewIndex)
            ArrCTL_LinkID(2, nMaxArr) = rsContractType!ContractorTypeLinkID
        End If
        
        rsContractType.MoveNext
    Loop

    bReading = False
    
End Sub


Private Sub Form_Load()
 
Dim sSql As String
 
    On Error GoTo err_handler
  
   FontFormControls Me
   
    With DataGrid
        .HeadLines = 1
        .HeadingStyle.BackColor = vb3DFace
        .HeadingStyle.Font.Bold = False
        .HeadingStyle.Alignment = dbgCenter
        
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
  
    
    With DataGrid.Splits(0)
        'ContractorID
        .Columns(0).Visible = False
        .Columns(0).Locked = True
        .Columns(0).AllowSizing = False
        
        'DataSource
        .Columns(1).Visible = False
        .Columns(1).Locked = True
        .Columns(1).AllowSizing = False
        
        'ContractorName
        .Columns(2).Visible = True
        .Columns(2).Locked = False
        .Columns(2).AllowSizing = True
        
    End With
    
    
    MaxCol = 10
    DataChanged = False
  
  
    'sSQL = "SELECT ContractorID, DataSourceID, ContractorName, Address1, Address2, Address3, "
    sSql = "SELECT ContractorID, ContractorName, Address1, Address2, Address3, " _
        & "   State, Country, PostCode, Comments " _
        & " FROM LU_MasterContractors "
        '& " WHERE DataSourceID = " & SqlChar(Cur_DataSource)
    sSql = sSql & " ORDER BY ContractorName "
      
    Set rsContract = New ADODB.Recordset
    RWEB_Open
    rsContract.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsContract.Properties("Update Criteria") = adCriteriaKey
    Set rsContract.ActiveConnection = Nothing
   RWEB_Close
    
    MaxRow = rsContract.RecordCount
    DataGrid.ReBind
    DataGrid.ApproxCount = MaxRow
    
    
    If MaxRow > 0 Then
        rsContract.MoveFirst
        DataGrid.Bookmark = MakeBookmark(rsContract.AbsolutePosition)
    End If
  
    Call ShowContractorTypes
  
exit_sub:
   RWEB_Close
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".Form_Load"
    LogError Err.Number, Err.Description, ThisModule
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

    If Me.Height < 6000 Then Me.Height = 6000
    If Me.Width < 9810 Then Me.Width = 9810

    btnClose.Left = Me.ScaleWidth - btnClose.Width - (Screen.TwipsPerPixelX * 4)
    btnClose.Top = Me.ScaleHeight - btnClose.Height - (Screen.TwipsPerPixelY * 4)
    
    btnDelete.Move (Screen.TwipsPerPixelX * 4), btnClose.Top
    
    lstContractorType.Left = Me.ScaleWidth - lstContractorType.Width - (Screen.TwipsPerPixelX * 4)
    lstContractorType.Top = (Screen.TwipsPerPixelY * 6)
    lstContractorType.Height = btnClose.Top - (Screen.TwipsPerPixelY * 12)
    'lstContractorType.Move Me.ScaleWidth - lstContractorType.Width - (Screen.TwipsPerPixelX * 4), (Screen.TwipsPerPixelY * 6), , btnClose.Top - (Screen.TwipsPerPixelY * 12)
    
    DataGrid.Move (Screen.TwipsPerPixelX * 4), lstContractorType.Top, lstContractorType.Left - (Screen.TwipsPerPixelX * 8), lstContractorType.Height

End Sub


Private Sub Form_Unload(Cancel As Integer)
    
    If Not (rsContract Is Nothing) Then
        Set rsContract = Nothing
    End If
    
    If Not (rsContractType Is Nothing) Then
        Set rsContractType = Nothing
    End If
    
    RWEB_Close
    
End Sub



Private Sub DataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If Len(Trim(DataGrid.Columns(ColIndex))) = 0 And ColIndex <> 0 And ColIndex <> 2 Then
        Exit Sub
    End If
  
    If Len(Trim(DataGrid.Columns(2))) = 0 Then
       MsgBox "This field " & DataGrid.Columns(2).Caption & ", must not be empty or blank", vbOKOnly, "Input Error"
       Cancel = True
    End If
      
'    Select Case ColIndex
'        'Case 2, 3, 4, 5, 6
'        '    If Not IsNumeric(tdbgSideTrack.Columns(ColIndex)) Then
'        '        MsgBox "This field must have a numeric value", vbOKOnly, "Input Error"
'        '        Cancel = True
'        '    End If
'        Case colContractorName  'ContractorName
'            If Len(Trim(DataGrid.Columns(ColIndex))) = 0 Then
'                MsgBox "This field must not be empty or blank", vbOKOnly, "Input Error"
'                Cancel = True
'            End If
'        Case Else
'        '
'    End Select
'
End Sub


Private Sub DataGrid_BeforeDelete(Cancel As Integer)
Dim sMsg As String

'    sMsg = "Delete Contractor '" & Trim$(DataGrid.Columns(colContractorName)) & "'?"
'    If MsgBox(sMsg, vbQuestion + vbOKCancel, "Confirm Delete?") = vbCancel Then
'        Cancel = -1
'        sDeleteID = ""
'        Exit Sub
'    End If
    
'    sDeleteID = DataGrid.Columns(colContractorID)
    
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
    If DataGrid.DataChanged Then
        DataGrid.Update
    End If
End Sub


'Private Sub DataGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
'  Dim rpos As Long
'
'  On Error GoTo err_handler
'
'  rpos = IndexFromBookmark(tdbgSideTrack.GetBookmark(0), 0)
'
'  If rpos >= abs_Start Then _
'      rsSideTrack.AbsolutePosition = rpos
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  ThisModule = Me.Name & ".tdbgSideTrack_RowColChange"
'  LogError Err.Number, Err.Description, ThisModule
'  Resume exit_sub
'
'End Sub


Private Sub DataGrid_SelChange(Cancel As Integer)


    DataGrid.SetFocus
  
 ' Dim rpos As Long
 '
 ' On Error GoTo err_handler
 '
 ' tdbgSideTrack.SetFocus
 ' rpos = IndexFromBookmark(tdbgSideTrack.GetBookmark(0), 0)
 '
 ' If rpos >= abs_Start Then _
 '   rsSideTrack.AbsolutePosition = rpos
 '
'exit_sub:
'  Exit Sub
'
'err_handler:
 ' ThisModule = Me.Name & ".tdbgSideTrack_SelChange"
'  LogError Err.Number, Err.Description, ThisModule
  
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
        rsContract.Update
        DataChanged = True
    End If
   
       
    'DataGrid.Enabled = False
    
exit_sub:
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".DataGrid_UnboundAddData"
    LogError Err.Number, Err.Description, ThisModule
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
    ThisModule = Me.Name & ".DataGrid_UnboundReadDataEx"
    LogError Err.Number, Err.Description, ThisModule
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
        rsContract.Update
        DataChanged = True
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".DataGrid_UnboundWriteData"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    
End Sub


Private Sub lstContractorType_ItemCheck(Item As Integer)
Dim sMsg As String
Dim rsTest As ADODB.Recordset
Dim sSql As String
Dim sKey As String
Dim bFound As Boolean
Dim lVar As Long
Dim bCanDelete As Boolean
    
    If bReading = True Then Exit Sub
    
    On Error GoTo err_handler
    
    If lstContractorType.Selected(Item) = False Then

        For lVar = 1 To UBound(ArrCTL_LinkID, 1)
            If CLng(ArrCTL_LinkID(1, lVar)) = Item Then
                RWEB_Open
                
                sSql = "SELECT COUNT(*) FROM Core_Header_Table " _
                    & " WHERE ContractorTypeLinkID = " & SqlChar(ArrCTL_LinkID(2, lVar))
            
                Set rsTest = New ADODB.Recordset
                rsTest.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
                Set rsTest.ActiveConnection = Nothing
                
                If rsTest.State = adStateOpen Then
                    If rsTest.EOF = False Then
                        bCanDelete = True
                        If rsTest.fields(0).Value <> 0 Then
                            bFound = True
                        End If
                    End If
                End If
                If Not (rsTest Is Nothing) Then
                    Set rsTest = Nothing
                End If
            
                If bFound = False Then
                    sSql = "SELECT COUNT(*) FROM Wireline_Header_Table " _
                        & " WHERE ContractorTypeLinkID = " & SqlChar(ArrCTL_LinkID(2, lVar))
                    
                    Set rsTest = New ADODB.Recordset
                    rsTest.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
                    Set rsTest.ActiveConnection = Nothing
                    
                    If rsTest.State = adStateOpen Then
                        If rsTest.EOF = False Then
                            bCanDelete = True
                            If rsTest.fields(0).Value <> 0 Then
                                bFound = True
                            End If
                        End If
                    End If
                    If Not (rsTest Is Nothing) Then
                        Set rsTest = Nothing
                    End If
                End If
                
                Exit For
                
            End If
        Next lVar
        
        If bFound = True Then
            sMsg = "You are unable to de-select this item as it is referenced elsewhere in the system."
            MsgBox sMsg, vbInformation, "Referenced Item"
            lstContractorType.Selected(Item) = True
            GoTo exit_sub
        End If
    End If
    
    DataChanged = True
    
exit_sub:
    If Not (rsTest Is Nothing) Then
        Set rsTest = Nothing
    End If
   RWEB_Close
    
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".lstContractorType_ItemCheck"
    Resume exit_sub

End Sub
