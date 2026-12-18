VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmCalcimetry 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Calcimetry "
   ClientHeight    =   6600
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7320
   ControlBox      =   0   'False
   HelpContextID   =   50
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   6600
   ScaleWidth      =   7320
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   5490
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmCalcimetry.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   6075
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   6000
      TabIndex        =   5
      Top             =   6090
      Width           =   1215
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   3120
      TabIndex        =   4
      Top             =   6090
      Width           =   1215
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1680
      TabIndex        =   3
      Top             =   6090
      Width           =   1215
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add..."
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   6090
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Calcimetry Intervals"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5835
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7095
      Begin TrueDBGrid80.TDBGrid dbgCalcimetry 
         Bindings        =   "frmCalcimetry.frx":02B5
         Height          =   5475
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   9657
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Report Date"
         Columns(0).DataField=   "Report Date"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Sequence"
         Columns(1).DataField=   "Sequence"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Top Depth (x)"
         Columns(2).DataField=   "Top Depth"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Bottom Depth (x)"
         Columns(3).DataField=   "Bottom Depth"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Calcite Range"
         Columns(4).DataField=   "Calcite"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Dolomite Range"
         Columns(5).DataField=   "Dolomite"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "QFT Range"
         Columns(6).DataField=   "QFT"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   7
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
         Splits(0)._ColumnProps(0)=   "Columns.Count=7"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1799"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1720"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8193"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1535"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1455"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=2"
         Splits(0)._ColumnProps(12)=   "Column(1).Visible=0"
         Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(14)=   "Column(2).Width=1667"
         Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=1588"
         Splits(0)._ColumnProps(17)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(18)=   "Column(2)._ColStyle=8193"
         Splits(0)._ColumnProps(19)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(20)=   "Column(3).Width=1799"
         Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=1720"
         Splits(0)._ColumnProps(23)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(24)=   "Column(3)._ColStyle=8193"
         Splits(0)._ColumnProps(25)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(26)=   "Column(4).Width=1931"
         Splits(0)._ColumnProps(27)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(4)._WidthInPix=1852"
         Splits(0)._ColumnProps(29)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(30)=   "Column(4)._ColStyle=8193"
         Splits(0)._ColumnProps(31)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(32)=   "Column(5).Width=2064"
         Splits(0)._ColumnProps(33)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(34)=   "Column(5)._WidthInPix=1984"
         Splits(0)._ColumnProps(35)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(36)=   "Column(5)._ColStyle=8193"
         Splits(0)._ColumnProps(37)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(38)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(41)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(42)=   "Column(6)._ColStyle=8193"
         Splits(0)._ColumnProps(43)=   "Column(6).Order=7"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=71,.parent=2,.namedParent=73"
         _StyleDefs(21)  =   "FilterBarStyle:id=74,.parent=1,.namedParent=76"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=72,.parent=71"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=75,.parent=74"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=28,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=50,.parent=37,.alignment=1,.locked=0"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=47,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=48,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=49,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=54,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=53,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=58,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=62,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=66,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=38,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=41"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=70,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=67,.parent=38,.alignment=3"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=68,.parent=39,.alignment=3"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=69,.parent=41"
         _StyleDefs(62)  =   "Named:id=29:Normal"
         _StyleDefs(63)  =   ":id=29,.parent=0"
         _StyleDefs(64)  =   "Named:id=30:Heading"
         _StyleDefs(65)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(66)  =   ":id=30,.wraptext=-1"
         _StyleDefs(67)  =   "Named:id=31:Footing"
         _StyleDefs(68)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(69)  =   "Named:id=32:Selected"
         _StyleDefs(70)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(71)  =   "Named:id=33:Caption"
         _StyleDefs(72)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(73)  =   "Named:id=34:HighlightRow"
         _StyleDefs(74)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(75)  =   "Named:id=35:EvenRow"
         _StyleDefs(76)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(77)  =   "Named:id=36:OddRow"
         _StyleDefs(78)  =   ":id=36,.parent=29"
         _StyleDefs(79)  =   "Named:id=73:RecordSelector"
         _StyleDefs(80)  =   ":id=73,.parent=30"
         _StyleDefs(81)  =   "Named:id=76:FilterBar"
         _StyleDefs(82)  =   ":id=76,.parent=29"
      End
   End
End
Attribute VB_Name = "frmCalcimetry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public dDate As Date
Private rs_Calcimetry As ADODB.Recordset
Private sNAmes As Variant
Private DataChanged As Boolean
'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    Dim index As Long
    Dim bm As Variant
    Dim fNAME As String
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
        bm = rs_Calcimetry.Bookmark
        On Error GoTo err_handler
        
        rs_Calcimetry.AbsolutePosition = index
    
        fNAME = sNAmes(Col)
        
        Select Case Col
          Case 0
            GetUserData = Format(rs_Calcimetry.Fields(fNAME).value, "DD-Mmm-YYYY")
          Case 2, 3
            Set fld = rs_Calcimetry.Fields(fNAME)
            X = cu.getX(stbl, fld.Name, fld.value)
            GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
          Case Else
            GetUserData = rs_Calcimetry.Fields(fNAME).value
        End Select
                    
        On Error Resume Next
        rs_Calcimetry.Bookmark = bm
        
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
Private Sub SendCaptionInfo()
  Dim sCap As String
    
  On Error GoTo err_handler
    
' Send the current caption information to the Add/Edit screen
     
' Top_Depth
  Set fld = rs_Calcimetry.Fields("Top_Depth")
  sCap = frmCalcimetryAddEdit.lblTopDepth.Caption
  frmCalcimetryAddEdit.lblTopDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
    & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Bottom_Depth
  Set fld = rs_Calcimetry.Fields("Bottom_Depth")
  sCap = frmCalcimetryAddEdit.lblBottomDepth.Caption
  frmCalcimetryAddEdit.lblBottomDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
    & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendCaptionInfo"
  Resume Next 'exit_sub
  
End Sub


Private Sub HandleEmptyGrid()
On Error GoTo 0

    ' Handles the "empty grid = show add/edit form"
    ' Force an addnew if no records present
     
    Dim i As Integer
    
    ' Only called if the form is on the screen
    ' (ie. not if called in initialisation)
    If (rs_Calcimetry.RecordCount = 0) And _
            (frmCalcimetry.Visible) Then
        If bWriteOK Then
            If (MsgBox("There are no Calcimetry intervals. Add one?", vbYesNo, "No intervals") = vbYes) Then
                btnAdd_Click
                'SendKeys "~"
            Else
                'Unload Me
                'btnOK_Click
                'SendKeys "~"
            End If
        Else
          MsgBox "There are no Calcimetry intervals."
          btnOK_Click
        End If
    End If
   
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
  Resume exit_sub
      
End Sub
Private Sub btnAdd_Click()
On Error GoTo err_handler

Dim lNewSeq As Long
Dim i As Integer
Dim rsDummy As ADODB.Recordset
Dim sSql As String
Dim lCurrentReport As String
Dim X As Variant

ShowStatus ("Adding new interval...")

lCurrentReport = frmMorning.lCurrentReport

' Create a new interval
If rs_Calcimetry.RecordCount = 0 Then
    lNewSeq = 1
Else
    ' Get the next sequence number
    rs_Calcimetry.Sort = "Seq ASC"
    rs_Calcimetry.MoveLast
    lNewSeq = rs_Calcimetry.Fields("Seq").value + 1
    rs_Calcimetry.Sort = "Top_Depth ASC"
End If


' Let the edit screen edit this new interval
Load frmCalcimetryAddEdit



'*********************************************************************
' Add Last Depth of previous interval - Modified By PB on the 22/6/97.
' This section searches for the last interval of the current recordset
' and defaults the Top_Depth of the new interval with the Bottom_Depth
' of the previous interval.  If no intervals exist, then search for
' last interval of previous report.  If no reports then enter a blank.
If (rs_Calcimetry.RecordCount > 0) Then
    Dim varBookmark As Variant
    varBookmark = rs_Calcimetry.Bookmark
    rs_Calcimetry.MoveLast
    Set fld = rs_Calcimetry.Fields("Bottom_Depth")
    X = cu.getX(stbl, fld.Name, fld.value)
    frmCalcimetryAddEdit.txtTopDepth.Text = Format(X, "0.00")
    rs_Calcimetry.Bookmark = varBookmark
Else
    'Check for last interval of previous morning report
    'sSQL = "SELECT * FROM MR_Calcimetry_Table " _
    '       & "WHERE [Well Sequence] = " & Str$(WellID) _
    '       & " ORDER BY Report_Date,[Sequence]"
    sSql = "SELECT MAX(MR_Calcimetry_Table.Bottom_Depth) AS MaxDepth " _
    & "FROM (MR_Calcimetry_Table INNER JOIN Morning_Report_Table ON " _
    & "MR_Calcimetry_Table.MRAuto = Morning_Report_Table.MRAuto) " _
    & "WHERE (Morning_Report_Table.HoleID = " & SqlChar(Current.Well.HoleID) & ")"
    
    ' Set rsDummy = db.OpenRecordset(sSQL)
    ' On Error Resume Next
    ' rsDummy.MoveLast
    Set rsDummy = New ADODB.Recordset
    rsDummy.CursorLocation = adUseClient
    RWEB_Open
    rsDummy.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsDummy.ActiveConnection = Nothing
    RWEB_Close
    If rsDummy.RecordCount > 0 Then
        frmCalcimetryAddEdit.txtTopDepth.Text = IIf(IsNull(rsDummy!MaxDepth), "", _
        rsDummy!MaxDepth)
        X = cu.getX(stbl, "Bottom_Depth", rsDummy!MaxDepth)
        frmCalcimetryAddEdit.txtTopDepth.Text = Format(X, "0.00")
    Else
        frmCalcimetryAddEdit.txtTopDepth.Text = ""
    End If
    rsDummy.Close
    Set rsDummy = Nothing
End If

' Clear text boxes
frmCalcimetryAddEdit.txtReportDate.Text = Format(dDate, "dd-Mmm-yyyy")
' frmCalcimetryAddEdit.txtTopDepth.Text = ""
frmCalcimetryAddEdit.txtBottomDepth.Text = ""
frmCalcimetryAddEdit.txtCalciteRange.Text = ""
frmCalcimetryAddEdit.txtDolomiteRange.Text = ""
frmCalcimetryAddEdit.txtQFTRange.Text = ""

'   annotate unit labels
SendCaptionInfo

frmCalcimetryAddEdit.InitialiseAdd
ShowStatus ("")
frmCalcimetryAddEdit.Show vbModal

' if OK, save the new interval
If frmCalcimetryAddEdit.Retval = ok Then
    rs_Calcimetry.AddNew
    rs_Calcimetry.Fields("MRCAuto").value = CreateGUID
    rs_Calcimetry.Fields("Report_Date").value = dDate
    rs_Calcimetry.Fields("Seq").value = lNewSeq
    rs_Calcimetry.Fields("MRAuto").value = lCurrentReport
    
    '   UOM conversion
    '   Top_Depth
    With frmCalcimetryAddEdit
      Set fld = rs_Calcimetry.Fields("Top_Depth")
      X = frmCalcimetryAddEdit.txtTopDepth.Text
      rs_Calcimetry.Fields("Top_Depth").value = cu.storeY(stbl, fld.Name, X)
      DataChanged = True
    

'   Bottom_Depth
    If .txtBottomDepth.DataChanged Then
        Set fld = rs_Calcimetry.Fields("Bottom_Depth")
        X = frmCalcimetryAddEdit.txtBottomDepth.Text
        rs_Calcimetry.Fields("Bottom_Depth").value = cu.storeY(stbl, fld.Name, X)
    End If

'   Calcite
    If .txtCalciteRange.DataChanged Then
        rs_Calcimetry.Fields("Calcite").value = _
        IIf(Len(frmCalcimetryAddEdit.txtCalciteRange.Text) > 0, _
        frmCalcimetryAddEdit.txtCalciteRange.Text, Null)
    End If
    If .txtDolomiteRange.DataChanged Then
        rs_Calcimetry.Fields("Dolomite").value = _
        IIf(Len(frmCalcimetryAddEdit.txtDolomiteRange.Text) > 0, _
        frmCalcimetryAddEdit.txtDolomiteRange.Text, Null)
    End If
    If .txtQFTRange.DataChanged Then
        rs_Calcimetry.Fields("QFT").value = _
        IIf(Len(frmCalcimetryAddEdit.txtQFTRange.Text) > 0, _
        frmCalcimetryAddEdit.txtQFTRange.Text, Null)
    End If
    End With
    rs_Calcimetry.Update
    DataChanged = True
    DoBatchUpdate
    MaxRow = rs_Calcimetry.RecordCount
    dbgCalcimetry.ReBind
    '  rs_Calcimetry.Bookmark = rs_Calcimetry.LastModified
    If MaxRow > 0 Then
        rs_Calcimetry.MoveLast
        dbgCalcimetry.Bookmark = MakeBookmark(rs_Calcimetry.AbsolutePosition)
    End If

    btnEdit.Enabled = bWriteOK And rs_Calcimetry.RecordCount > 0
    btnDelete.Enabled = bWriteOK And rs_Calcimetry.RecordCount > 0

End If

Unload frmCalcimetryAddEdit
   
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnAdd_Click"
  Resume Next 'exit_sub
      
End Sub
Private Sub btnDelete_Click()
On Error GoTo err_handler

    Dim sMsg As String
    Dim i As Integer
  
    Dim rpos As Long
    
        sMsg = "Delete this interval?"
        If (MsgBox(sMsg, vbOKCancel, "Interval Delete") = vbOK) Then
            ' Delete the interval
            rpos = rs_Calcimetry.AbsolutePosition
            rs_Calcimetry.Delete
            DataChanged = True
            DoBatchUpdate
            MaxRow = rs_Calcimetry.RecordCount
            dbgCalcimetry.ReBind
            If MaxRow > 0 Then
              If MaxRow < rpos Then
                rs_Calcimetry.MoveLast
                dbgCalcimetry.Bookmark = MakeBookmark(rs_Calcimetry.AbsolutePosition)
              Else
                dbgCalcimetry.ApproxCount = MaxRow
              End If
            End If
              
            btnEdit.Enabled = bWriteOK And rs_Calcimetry.RecordCount > 0
            btnDelete.Enabled = bWriteOK And rs_Calcimetry.RecordCount > 0
            
            HandleEmptyGrid
            
        End If
   
   
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
  Resume exit_sub
      
End Sub
Private Sub btnEdit_Click()
On Error GoTo err_handler

  Dim lNewSeq As Long
  Dim i As Integer
  Dim bm As Variant
  Dim X As Variant

  DataChanged = False
  ShowStatus ("Loading interval...")
  Load frmCalcimetryAddEdit
    
' Send the current interval info
  frmCalcimetryAddEdit.txtReportDate.Text = IIf(IsNull(rs_Calcimetry.Fields("Report_Date").value), _
    "", Format(rs_Calcimetry.Fields("Report_Date").value, "dd-Mmm-yyyy"))
    
' convert depths into output display units
' Top_Depth
  Set fld = rs_Calcimetry.Fields("Top_Depth")
  X = cu.getX(stbl, fld.Name, fld.value)
  frmCalcimetryAddEdit.txtTopDepth = Format(X, "0.00")
  
' Bottom_Depth
  Set fld = rs_Calcimetry.Fields("Bottom_Depth")
  X = cu.getX(stbl, fld.Name, fld.value)
  frmCalcimetryAddEdit.txtBottomDepth = Format(X, "0.00")
  
  frmCalcimetryAddEdit.txtCalciteRange.Text = Field2Text(rs_Calcimetry.Fields("Calcite").value)
  frmCalcimetryAddEdit.txtDolomiteRange.Text = Field2Text(rs_Calcimetry.Fields("Dolomite").value)
  frmCalcimetryAddEdit.txtQFTRange.Text = Field2Text(rs_Calcimetry.Fields("QFT").value)
  frmCalcimetryAddEdit.InitialiseEdit
  
' annotate units labels
  SendCaptionInfo
  
  ShowStatus ("")
  frmCalcimetryAddEdit.Show vbModal
  
  If frmCalcimetryAddEdit.Retval = ok Then
'   rs_Calcimetry.Edit
    
'   Receive the current interval info, already validated
    
'   UOM conversion
'   Top_Depth
    With frmCalcimetryAddEdit
    If .txtTopDepth.DataChanged Then
        Set fld = rs_Calcimetry.Fields("Top_Depth")
        X = frmCalcimetryAddEdit.txtTopDepth.Text
        rs_Calcimetry.Fields("Top_Depth").value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
    End If

'   Bottom_Depth
    If .txtBottomDepth.DataChanged Then
        Set fld = rs_Calcimetry.Fields("Bottom_Depth")
        X = frmCalcimetryAddEdit.txtBottomDepth.Text
        rs_Calcimetry.Fields("Bottom_Depth").value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
    End If
    
'   Calcite
    If .txtCalciteRange.DataChanged Then
        rs_Calcimetry.Fields("Calcite").value = _
          IIf(Len(frmCalcimetryAddEdit.txtCalciteRange.Text) > 0, _
            frmCalcimetryAddEdit.txtCalciteRange.Text, Null)
        DataChanged = True
    End If
    If .txtDolomiteRange.DataChanged Then
        rs_Calcimetry.Fields("Dolomite").value = _
          IIf(Len(frmCalcimetryAddEdit.txtDolomiteRange.Text) > 0, _
            frmCalcimetryAddEdit.txtDolomiteRange.Text, Null)
        DataChanged = True
    End If
    If .txtQFTRange.DataChanged Then
        rs_Calcimetry.Fields("QFT").value = _
          IIf(Len(frmCalcimetryAddEdit.txtQFTRange.Text) > 0, _
            frmCalcimetryAddEdit.txtQFTRange.Text, Null)
        DataChanged = True
    End If
    End With
    If DataChanged Then
        rs_Calcimetry.Update
        DoBatchUpdate
        bm = rs_Calcimetry.Bookmark
        dbgCalcimetry.ReBind
        If MaxRow > 0 Then
            rs_Calcimetry.Bookmark = bm
            dbgCalcimetry.Bookmark = MakeBookmark(rs_Calcimetry.AbsolutePosition)
        End If
    End If
  End If
  
  Unload frmCalcimetryAddEdit
   
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnEdit_Click"
  Resume exit_sub
          
End Sub
Private Sub btnOK_Click()
  DoBatchUpdate
  Unload Me
  
End Sub

Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "6AM_Calcimetry"
   Call ConvertGridToExcel(Me, dbgCalcimetry, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub dbgCalcimetry_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim rpos As Long
    
  On Error GoTo err_handler
    
  rpos = IndexFromBookmark(dbgCalcimetry.GetBookmark(0), 0)
    
  If rpos >= abs_Start Then _
    rs_Calcimetry.AbsolutePosition = rpos
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgCalcimetry_RowColChange"
  Resume exit_sub
           
End Sub

Private Sub dbgCalcimetry_SelChange(Cancel As Integer)
Dim rpos As Long
    
  On Error GoTo err_handler
    
  rpos = IndexFromBookmark(dbgCalcimetry.GetBookmark(0), 0)
    
  If rpos >= abs_Start Then _
    rs_Calcimetry.AbsolutePosition = rpos
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgCalcimetry_SelChange"
  Resume exit_sub
           
End Sub

Private Sub dbgCalcimetry_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
      dbgCalcimetry.ApproxCount = MaxRow
      
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgCalcimetry_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub Form_Activate()
Static bBeenHere As Boolean

    If Not bBeenHere Then
        bBeenHere = True
        HandleEmptyGrid
    End If
End Sub

Private Sub Form_Load()
On Error GoTo err_handler

  Dim i As Integer
  Dim sSql As String
  Dim lCurrentReport As String
  Dim sCap As String
    
  FontFormControls Me
  
' set units conversion object
  Set cu = frmMorningDate.cu
  stbl = "MR_Calcimetry_Table"

    
  lCurrentReport = frmMorning.lCurrentReport
  DataChanged = False
        
' Datasource Initialisation
  sSql = "SELECT MRCAuto, MRAuto, Report_Date, Seq, Top_Depth, " _
    & "Bottom_Depth, Calcite, Dolomite, QFT FROM  MR_Calcimetry_Table " _
    & "Where (MR_Calcimetry_Table.MRAuto = " & SqlChar(lCurrentReport) & ")" _
    & " ORDER BY MR_Calcimetry_Table.Top_Depth"

  Set rs_Calcimetry = New ADODB.Recordset
  rs_Calcimetry.CursorLocation = adUseClient
  RWEB_Open
  rs_Calcimetry.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_Calcimetry.Properties("Update Criteria") = adCriteriaKey
  Set rs_Calcimetry.ActiveConnection = Nothing
  rs_Calcimetry("Top_Depth").Properties("Optimize") = True
  rs_Calcimetry("Seq").Properties("Optimize") = True
  RWEB_Close
  
  sNAmes = Array("Report_Date", "Seq", _
     "Top_Depth", "Bottom_Depth", "Calcite", "Dolomite", "QFT")
  
'
' set units labels on grid-column headings
'
' Top_Depth
  Set fld = rs_Calcimetry.Fields("Top_Depth")
  sCap = dbgCalcimetry.Columns(2).Caption
  dbgCalcimetry.Columns(2).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Bottom_Depth
  Set fld = rs_Calcimetry.Fields("Bottom_Depth")
  sCap = dbgCalcimetry.Columns(3).Caption
  dbgCalcimetry.Columns(3).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  
' setup grid
  MaxRow = rs_Calcimetry.RecordCount
  MaxCol = 7
  dbgCalcimetry.ReBind
  If MaxRow > 0 Then
    rs_Calcimetry.MoveLast
    dbgCalcimetry.Bookmark = MakeBookmark(rs_Calcimetry.AbsolutePosition)
  End If
   
  btnAdd.Enabled = bWriteOK
  btnDelete.Enabled = bWriteOK And MaxRow > 0
    
   If Not bWriteOK Then
      btnEdit.Caption = "&View..."
   End If
  'xCentre Me
 
   
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
      
End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  If Not rs_Calcimetry Is Nothing Then
    rs_Calcimetry.Close
    Set rs_Calcimetry = Nothing
  End If
  
 ' db.Close
 ' Set db = Nothing
  
End Sub
Private Sub DoBatchUpdate()

    On Error GoTo err_handler
    
    If DataChanged Then
        RWEB_Open
        Set rs_Calcimetry.ActiveConnection = cnRweb
        rs_Calcimetry.UpdateBatch
        Set rs_Calcimetry.ActiveConnection = Nothing
        DataChanged = False
        RWEB_Close
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
    Resume exit_sub
    
End Sub

