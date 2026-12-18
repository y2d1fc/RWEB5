VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmDGRSuiteSelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Logging Suites"
   ClientHeight    =   2610
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6705
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   2610
   ScaleWidth      =   6705
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   3360
      TabIndex        =   3
      Top             =   2040
      Width           =   1335
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   1800
      TabIndex        =   2
      Top             =   2040
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Logging Suite"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6495
      Begin TrueDBGrid80.TDBGrid dbgLoggingSuites 
         Height          =   1455
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   6255
         _ExtentX        =   11033
         _ExtentY        =   2566
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Suite"
         Columns(0).DataField=   "Suite"
         Columns(0).DataWidth=   255
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Date Start"
         Columns(1).DataField=   "Date Start"
         Columns(1).DataWidth=   19
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Date End"
         Columns(2).DataField=   "Date End"
         Columns(2).DataWidth=   19
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Bit Size (x)"
         Columns(3).DataField=   "Bit Size"
         Columns(3).DataWidth=   23
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Drillers Depth (x)"
         Columns(4).DataField=   "Drillers Depth"
         Columns(4).DataWidth=   23
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   5
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=5"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1614"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1535"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1931"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1852"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=1"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(1)._AlignLeft=0"
         Splits(0)._ColumnProps(14)=   "Column(2).Width=2249"
         Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=2170"
         Splits(0)._ColumnProps(17)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(18)=   "Column(2)._ColStyle=1"
         Splits(0)._ColumnProps(19)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(20)=   "Column(2)._AlignLeft=0"
         Splits(0)._ColumnProps(21)=   "Column(3).Width=2064"
         Splits(0)._ColumnProps(22)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._WidthInPix=1984"
         Splits(0)._ColumnProps(24)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(25)=   "Column(3)._ColStyle=1"
         Splits(0)._ColumnProps(26)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(27)=   "Column(3)._AlignLeft=0"
         Splits(0)._ColumnProps(28)=   "Column(4).Width=2223"
         Splits(0)._ColumnProps(29)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(30)=   "Column(4)._WidthInPix=2143"
         Splits(0)._ColumnProps(31)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(32)=   "Column(4)._ColStyle=1"
         Splits(0)._ColumnProps(33)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(34)=   "Column(4)._AlignLeft=0"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   1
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
         _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=780,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bold=0,.fontsize=780,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=59,.parent=2,.namedParent=61"
         _StyleDefs(21)  =   "FilterBarStyle:id=62,.parent=1,.namedParent=64"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=60,.parent=59"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=63,.parent=62"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=24,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=28,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=50,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=47,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=48,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=49,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=54,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=53,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=58,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=57,.parent=41"
         _StyleDefs(54)  =   "Named:id=29:Normal"
         _StyleDefs(55)  =   ":id=29,.parent=0"
         _StyleDefs(56)  =   "Named:id=30:Heading"
         _StyleDefs(57)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(58)  =   ":id=30,.wraptext=-1"
         _StyleDefs(59)  =   "Named:id=31:Footing"
         _StyleDefs(60)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(61)  =   "Named:id=32:Selected"
         _StyleDefs(62)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(63)  =   "Named:id=33:Caption"
         _StyleDefs(64)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(65)  =   "Named:id=34:HighlightRow"
         _StyleDefs(66)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(67)  =   "Named:id=35:EvenRow"
         _StyleDefs(68)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(69)  =   "Named:id=36:OddRow"
         _StyleDefs(70)  =   ":id=36,.parent=29"
         _StyleDefs(71)  =   "Named:id=61:RecordSelector"
         _StyleDefs(72)  =   ":id=61,.parent=30"
         _StyleDefs(73)  =   "Named:id=64:FilterBar"
         _StyleDefs(74)  =   ":id=64,.parent=29"
      End
   End
End
Attribute VB_Name = "frmDGRSuiteSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rs_LoggingSuites As ADODB.Recordset
'UOM Conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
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
        bm = rs_LoggingSuites.Bookmark
        On Error GoTo err_handler

        rs_LoggingSuites.AbsolutePosition = Index

        Select Case Col
            Case 0
                GetUserData = rs_LoggingSuites![Suite]
            Case 1
                GetUserData = Format(rs_LoggingSuites!Date_Start, "DD-Mmm-YYYY")
            Case 2
                GetUserData = Format(rs_LoggingSuites!Date_End, "DD-Mmm-YYYY")
            Case 3
              Set fld = rs_LoggingSuites.fields("Bit_Size")
              X = cu.getX(stbl, fld.Name, fld.value)
              If cu.Label = "mm" Then
                GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
              Else
                GetUserData = IIf(IsNull(X), Null, Format(X, "0.000"))
              End If
            Case 4
              Set fld = rs_LoggingSuites.fields("Drillers_Depth")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case Else
                'this should not have happened!
        End Select

        On Error Resume Next
        rs_LoggingSuites.Bookmark = bm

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

Private Sub btnCancel_Click()
'frmMorning.RetVal = Cancel
frmMorning.lLoggingSuite = ""
Unload Me
End Sub

Private Sub btnOK_Click()

    frmMorning.lLoggingSuite = rs_LoggingSuites![WHAuto]
 '   frmMorning.RetVal = OK
    Unload Me
    
End Sub

Private Sub dsLoggingSuites_Validate(Action As Integer, Save As Integer)

End Sub

Private Sub dbgLoggingSuites_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Dim rpos As Long

    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgLoggingSuites.GetBookmark(0), 0)

    If rpos >= abs_Start Then _
       rs_LoggingSuites.AbsolutePosition = rpos


exit_sub:
    Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingSuites_RowColChange"
  Resume exit_sub
        
       
End Sub

Private Sub dbgLoggingSuites_SelChange(Cancel As Integer)
    Dim rpos As Long

    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgLoggingSuites.GetBookmark(0), 0)

    If rpos >= abs_Start Then _
       rs_LoggingSuites.AbsolutePosition = rpos


exit_sub:
    Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingSuites_SelChange"
  Resume exit_sub
        
End Sub

Private Sub dbgLoggingSuites_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    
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
    dbgLoggingSuites.ApproxCount = MaxRow

exit_sub:
    Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingSuites_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub Form_Activate()
   If rs_LoggingSuites.RecordCount = 0 Then
      MsgBox "No Logging Suites to display", vbOKOnly
      frmMorning.lLoggingSuite = ""
      Unload Me
   End If
End Sub

Private Sub Form_Load()
On Error GoTo err_handler

  Dim sSql As String
   Dim sCap As String
    
 FontFormControls Me
 
' set units conversion object
  Set cu = frmMorningDate.cu
  stbl = "Wireline_Header_Table"


  frmMorning.lLoggingSuite = 0
    
' Set db = OpenDatabase(sdbpathname)
  sSql = "select WHAuto, Suite, Date_Start, Date_End, Bit_Size, " _
    & "Drillers_Depth from Wireline_Header_Table " _
    & " WHERE (((Wireline_Header_Table.HoleId)= " & SqlChar(Current.Well.HoleID) & "))" _
    & " ORDER BY Wireline_Header_Table.[Dates]"
    
  Set rs_LoggingSuites = New ADODB.Recordset
  rs_LoggingSuites.CursorLocation = adUseClient
  RWEB_Open
  rs_LoggingSuites.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_LoggingSuites.ActiveConnection = Nothing
  RWEB_Close
  
'
' set units labels on grid-column headings
'
' Bit_Size
  Set fld = rs_LoggingSuites.fields("Bit_Size")
  sCap = dbgLoggingSuites.Columns(3).Caption
  dbgLoggingSuites.Columns(3).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  
' Drillers_Depth
  Set fld = rs_LoggingSuites.fields("Drillers_Depth")
  sCap = dbgLoggingSuites.Columns(4).Caption
  dbgLoggingSuites.Columns(4).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  
' setup grid data
  MaxRow = rs_LoggingSuites.RecordCount
  MaxCol = 5
  dbgLoggingSuites.ReBind
  If MaxRow > 0 Then
    rs_LoggingSuites.MoveLast
    dbgLoggingSuites.Bookmark = MakeBookmark(rs_LoggingSuites.AbsolutePosition)
  End If
       
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume exit_sub
        
End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  If Not rs_LoggingSuites Is Nothing Then
    rs_LoggingSuites.Close
    Set rs_LoggingSuites = Nothing
  End If
  
'  db.Close
'  Set db = Nothing

End Sub
