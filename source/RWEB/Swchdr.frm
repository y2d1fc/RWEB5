VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmSWCMain 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Percussion Sidewall Cores"
   ClientHeight    =   5835
   ClientLeft      =   1005
   ClientTop       =   2805
   ClientWidth     =   13905
   ControlBox      =   0   'False
   HelpContextID   =   7
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5835
   ScaleWidth      =   13905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   12630
      MaskColor       =   &H00FF00FF&
      Picture         =   "Swchdr.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4770
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdReport 
      Caption         =   "&Reports..."
      Height          =   375
      Left            =   12300
      TabIndex        =   5
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   12300
      TabIndex        =   0
      Top             =   5340
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Percussion SWC's"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   12000
      TabIndex        =   1
      Top             =   120
      Width           =   1815
      Begin VB.CommandButton btnShots 
         Caption         =   "&P-SWC Data..."
         Height          =   375
         Left            =   300
         TabIndex        =   2
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Select Logging Suite/Run"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5595
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   11715
      Begin TrueDBGrid80.TDBGrid dbgSWCLoggingSuites 
         Height          =   5205
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   11445
         _ExtentX        =   20188
         _ExtentY        =   9181
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Date"
         Columns(0).DataField=   "Date"
         Columns(0).NumberFormat=   "Medium Date"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Suite"
         Columns(1).DataField=   "Suite"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Run"
         Columns(2).DataField=   "Engineers"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Tool String"
         Columns(3).DataField=   "Witnesses"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Depth From    (x)"
         Columns(4).DataField=   "Max BHT Temp"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "   Depth To      (x)"
         Columns(5).DataField=   "Max Deviation"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   6
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=6"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2434"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2355"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8193"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1984"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1905"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8193"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=1720"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1640"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=1"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=8520"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=8440"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=0"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=2355"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=2275"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=8193"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=1958"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=1879"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=8193"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=6"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   1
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=127,.parent=2,.namedParent=129"
         _StyleDefs(21)  =   "FilterBarStyle:id=130,.parent=1,.namedParent=132"
         _StyleDefs(22)  =   "Splits(0).Style:id=37,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=46,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=38,.parent=2"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=39,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=40,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=42,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=41,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=43,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=44,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=45,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=128,.parent=127"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=131,.parent=130"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=28,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=54,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=53,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=74,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=71,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=72,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=73,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=78,.parent=37,.alignment=0,.locked=0"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=75,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=76,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=77,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=102,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=99,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=100,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=101,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=106,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=103,.parent=38,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=104,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=105,.parent=41"
         _StyleDefs(58)  =   "Named:id=29:Normal"
         _StyleDefs(59)  =   ":id=29,.parent=0"
         _StyleDefs(60)  =   "Named:id=30:Heading"
         _StyleDefs(61)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(62)  =   ":id=30,.wraptext=-1"
         _StyleDefs(63)  =   "Named:id=31:Footing"
         _StyleDefs(64)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(65)  =   "Named:id=32:Selected"
         _StyleDefs(66)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(67)  =   "Named:id=33:Caption"
         _StyleDefs(68)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(69)  =   "Named:id=34:HighlightRow"
         _StyleDefs(70)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(71)  =   "Named:id=35:EvenRow"
         _StyleDefs(72)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(73)  =   "Named:id=36:OddRow"
         _StyleDefs(74)  =   ":id=36,.parent=29"
         _StyleDefs(75)  =   "Named:id=129:RecordSelector"
         _StyleDefs(76)  =   ":id=129,.parent=30"
         _StyleDefs(77)  =   "Named:id=132:FilterBar"
         _StyleDefs(78)  =   ":id=132,.parent=29"
      End
   End
End
Attribute VB_Name = "frmSWCMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public rs_SWCLoggingSuite As ADODB.Recordset
Public lCurrentLoggingSuite As String
Public lCurrentLoggingRun As String
Public lSuite As String 'Long
Public lRun As String 'Long
Public lSequence As Long

'UOM conversion
Public cu As UOM
Private stbl As String
Private fld As ADODB.Field


 

Private Sub btnOK_Click()
   Unload Me
End Sub


Private Sub btnShots_Click()
    
    Dim dummy As Integer
    Dim sMsg As String
    Dim sBM As Variant
    Dim savemaxrow As Long
    Dim savemaxcol As Integer
    
    On Error GoTo err_handler

    If (rs_SWCLoggingSuite.RecordCount = 0) Then
        sMsg = "No Sidewall Core Runs to edit." & vbCrLf & "Use Add New to add a new Target"
        dummy = MsgBox(sMsg, vbOKOnly + vbExclamation, sAppName)
    Else
        sBM = rs_SWCLoggingSuite.Bookmark
       
    '   save grid
        savemaxrow = MaxRow
        savemaxcol = MaxCol
        
        lCurrentLoggingSuite = rs_SWCLoggingSuite![WHAuto]
        lCurrentLoggingRun = rs_SWCLoggingSuite![WRAuto]

        ShowStatus ("Loading SWC Shots and Lithologies for " & Trim(Current.Well.Name) & "...")
        Screen.MousePointer = vbHourglass
        Load frmSWC
        
        
        lSuite = rs_SWCLoggingSuite![Suite]
        lRun = rs_SWCLoggingSuite!Run_Number
        frmSWC.lCurrentSWCRun = lCurrentLoggingRun
        
        frmSWC.Initialise (True) ' True = allow editing
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        frmSWC.Show vbModal
    
    '   reset grid
        MaxRow = savemaxrow
        MaxCol = savemaxcol
        rs_SWCLoggingSuite.Bookmark = sBM
    
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnShots_Click"
  Resume Next 'exit_sub
  
End Sub


Private Sub cmdDiscuss_Click()
'Dim frm As frmDiscussion
'
'   On Error GoTo err_handler
'
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Loading Discussion Form...")
'
'   Set frm = New frmDiscussion
'
'   frm.LinkModule = SidewallCore
   Discussions SidewallCore
'
'   frm.Show vbModal, Me
'
'exit_sub:
'   ReleaseObject frm
'
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")
'
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".cmdDiscuss_Click()"
'   Resume exit_sub
End Sub



Private Sub cmdReport_Click()
  'lSequence = rs_SWCLoggingSuite.Fields("Sequence")
  lCurrentLoggingSuite = rs_SWCLoggingSuite.Fields("WHAuto")
  lCurrentLoggingRun = rs_SWCLoggingSuite.Fields("WRAuto")
  lSuite = rs_SWCLoggingSuite.Fields("Run_Number")
  lRun = rs_SWCLoggingSuite.Fields("Suite")
  frmSWCReports.Show vbModal
End Sub

Private Sub dbgSWCLoggingSuites_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Dim rpos As Long
  
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgSWCLoggingSuites.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then _
      rs_SWCLoggingSuite.AbsolutePosition = rpos
      
'Dim bk1 As String, bk2 As String, Suite As Long

'Call HighlightGridRow(dbgSWCLoggingSuites, dsSWCLoggingSuite)

'bk1 = LastRow
'bk2 = dbgSWCLoggingSuites.Bookmark
'If bk1 <> bk2 Then
'    Screen.MousePointer = vbHourglass
'    Suite = rs_SWCLoggingSuite.Fields("WHAuto").Value
'    dsSWCLoggingRuns.RecordSource = "SELECT Wireline_Run_Table.*" _
'            & " FROM Wireline_Header_Table INNER JOIN Wireline_Run_Table " _
'            & " ON Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto" _
'            & " WHERE (((Wireline_Header_Table.[Well Sequence])= " & WellID & ")" _
'            & " AND ((Wireline_Run_Table.WHAuto)= " & Suite & "))" _
'            & " ORDER BY Wireline_Run_Table.[Sequence], Wireline_Run_Table.Run_Number"
'    dsSWCLoggingRuns.Refresh
'    Screen.MousePointer = vbDefault
'End If

exit_function:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgSWCLoggingSuites_RowColChange"
  Resume exit_function

End Sub
Private Sub dbgSWCLoggingSuites_SelChange(Cancel As Integer)
    Dim rpos As Long
  
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgSWCLoggingSuites.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then _
      rs_SWCLoggingSuite.AbsolutePosition = rpos
      
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgSWCLoggingSuites_SelChange"
  Resume exit_sub

End Sub

Private Sub dbgSWCLoggingSuites_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer, j As Integer
    Dim RowsFetched As Integer, i As Long
    Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo 0 'err_handler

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
            RowBuf.value(i, j) = GetUserData(Bookmark, _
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
      dbgSWCLoggingSuites.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgSWCLoggingSuites_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub Form_Activate()
    HandleEmptyGrid
End Sub
Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long, savebm As Variant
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
        savebm = rs_SWCLoggingSuite.Bookmark
        On Error GoTo err_handler
        
        rs_SWCLoggingSuite.AbsolutePosition = index
        
        Select Case Col
            Case 0
              GetUserData = rs_SWCLoggingSuite![Dates]
            Case 1
              GetUserData = rs_SWCLoggingSuite![Suite]
            Case 2
              GetUserData = rs_SWCLoggingSuite!Run_Number
            Case 3
              GetUserData = rs_SWCLoggingSuite!Tool_String
            Case 4
              Set fld = rs_SWCLoggingSuite.Fields("Log_From_Depth")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 5
              Set fld = rs_SWCLoggingSuite.Fields("Log_To_Depth")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case Else
              'this should not have happened!
        End Select
    End If
    
    On Error Resume Next
    rs_SWCLoggingSuite.Bookmark = savebm
    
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

Private Sub HandleEmptyGrid()
   Dim sMsg As String
   
   On Error GoTo err_handler
   
    If (rs_SWCLoggingSuite.RecordCount = 0) And _
            (frmSWCMain.Visible) Then
            
            sMsg = "There are no Logging Suites with Runs." & vbCr _
              & vbCr & "General steps to create a logging run:-" _
              & vbCr & "1.  Go to the Logging screen" _
              & vbCr & "2.  Add a logging suite" _
              & vbCr & "3.  Define a mud record for new suite" _
              & vbCr & "4.  Add a logging run."

            If (MsgBox(sMsg, vbOKOnly + vbInformation, "No Logging Suites with Runs") = vbOK) Then
                Unload Me
            End If
    End If

exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
  Resume exit_sub
  
End Sub
Private Sub Form_Load()
 
  Dim sSql As String, Criteria As String
  Dim sCap As String
    
  
  On Error GoTo err_handler
  FontFormControls Me
  
' set units conversion object
  Set cu = New UOM
  cu.connectionString = cnRweb.connectionString
  cu.Load cu.connectionString, Cur_DisplayUnit
  stbl = "Wireline_Run_Table"
  
  
  frmSWCMain.Caption = sAppName & "  -  " & Current.Well.Name
  
  sSql = "SELECT Wireline_Header_Table.Dates, Wireline_Header_Table.Suite, " _
    & " Wireline_Run_Table.Run_Number, Wireline_Run_Table.Tool_String, " _
    & " Wireline_Run_Table.Log_From_Depth , Wireline_Run_Table.Log_To_Depth, " _
    & " Wireline_Header_Table.WHAuto, Wireline_Run_Table.WRAuto " _
    & " FROM (Wireline_Header_Table INNER JOIN Wireline_Run_Table ON " _
    & " Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto) " _
    & " WHERE (((Wireline_Header_Table.HoleID) = " & SqlChar(Current.Well.HoleID) & "))" _
    & " ORDER BY Wireline_Header_Table.Suite, Wireline_Run_Table.Seq,Wireline_Run_Table.Run_Number"
    
' Set db = OpenDatabase(sdbpathname)
' Set rs_SWCLoggingSuite = db.OpenRecordset(sSQL, dbOpenDynaset)
  
' First check to see if a logging suite exists, then proceed
' On Error Resume Next
' rs_SWCLoggingSuite.MoveLast
' On Error GoTo err_handler

  Set rs_SWCLoggingSuite = New ADODB.Recordset
  rs_SWCLoggingSuite.CursorLocation = adUseClient
  RWEB_Open
  rs_SWCLoggingSuite.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_SWCLoggingSuite.ActiveConnection = Nothing
  RWEB_Close
  
  
' try and locate a SWC run
  If rs_SWCLoggingSuite.RecordCount > 0 Then
    Criteria = "(Tool_String LIKE '%CST%') OR (Tool_String LIKE '%SWC%')"
    rs_SWCLoggingSuite.Filter = Criteria
    If rs_SWCLoggingSuite.RecordCount > 0 Then
      rs_SWCLoggingSuite.MoveLast
      Criteria = "WRAuto=" & SqlChar(rs_SWCLoggingSuite.Fields("WRAuto").value)
      rs_SWCLoggingSuite.Filter = ""
      rs_SWCLoggingSuite.MoveLast
      rs_SWCLoggingSuite.Find Criteria, 0, adSearchBackward
      If rs_SWCLoggingSuite.BOF Then rs_SWCLoggingSuite.MoveFirst
    Else
      rs_SWCLoggingSuite.Filter = ""
    End If
  End If
  
'
' set units labels on grid-column headings
'
' Log from depth
  Set fld = rs_SWCLoggingSuite.Fields("Log_From_Depth")
  sCap = dbgSWCLoggingSuites.Columns(4).Caption
  dbgSWCLoggingSuites.Columns(4).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Log to depth
  Set fld = rs_SWCLoggingSuite.Fields("Log_To_Depth")
  sCap = dbgSWCLoggingSuites.Columns(5).Caption
  dbgSWCLoggingSuites.Columns(5).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
          
' setup grid
  MaxRow = rs_SWCLoggingSuite.RecordCount
  MaxCol = 6
  dbgSWCLoggingSuites.Columns(0).Merge = dbgMergeFree
  dbgSWCLoggingSuites.Columns(1).Merge = dbgMergeFree
  dbgSWCLoggingSuites.ReBind
  If MaxRow > 0 Then _
    dbgSWCLoggingSuites.Bookmark = MakeBookmark(rs_SWCLoggingSuite.AbsolutePosition)
     
     
  cmdReport.Enabled = MaxRow > 0
  
  'xCentre Me
  
    ' ## Check module security
    cmdDiscuss.Enabled = modMain.blnReadDiscussions
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
  
End Sub


Private Sub Form_Resize()
   Frame2.Left = Me.ScaleWidth - Frame2.Width - (Screen.TwipsPerPixelX * 6)
   Frame3.Width = Frame2.Left - Frame3.Left - (Screen.TwipsPerPixelX * 8)
   dbgSWCLoggingSuites.Width = Frame3.Width - dbgSWCLoggingSuites.Left - (Screen.TwipsPerPixelX * 8)
   
   btnOK.Left = Frame2.Left + btnShots.Left
   cmdReport.Left = btnOK.Left
   
   cmdDiscuss.Left = btnOK.Left + (btnOK.Width / 2) - (cmdDiscuss.Width / 2)
End Sub


Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  If Not rs_SWCLoggingSuite Is Nothing Then
    rs_SWCLoggingSuite.Close
    Set rs_SWCLoggingSuite = Nothing
  End If
  
' db.Close
' Set db = Nothing
  
End Sub

