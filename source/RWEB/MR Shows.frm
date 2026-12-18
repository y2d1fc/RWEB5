VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmShows 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Hydrocarbon Shows"
   ClientHeight    =   6225
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7950
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   HelpContextID   =   55
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   6225
   ScaleWidth      =   7950
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   6165
      MaskColor       =   &H00FF00FF&
      Picture         =   "MR Shows.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5745
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   6720
      TabIndex        =   5
      Top             =   5730
      Width           =   1095
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   3000
      TabIndex        =   4
      Top             =   5730
      Width           =   1095
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1680
      TabIndex        =   3
      Top             =   5730
      Width           =   1095
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add..."
      Height          =   375
      Left            =   360
      TabIndex        =   2
      Top             =   5730
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Hydrocarbon Shows"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5475
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7695
      Begin TrueDBGrid80.TDBGrid dbgShows 
         Bindings        =   "MR Shows.frx":02B5
         Height          =   5025
         Left            =   120
         TabIndex        =   1
         Top             =   300
         Width           =   7455
         _ExtentX        =   13150
         _ExtentY        =   8864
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
         Columns(4).Caption=   "Percent Range"
         Columns(4).DataField=   "Percent Range"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Shows"
         Columns(5).DataField=   "Shows"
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
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1614"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1535"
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
         Splits(0)._ColumnProps(20)=   "Column(3).Width=1535"
         Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=1455"
         Splits(0)._ColumnProps(23)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(24)=   "Column(3)._ColStyle=8193"
         Splits(0)._ColumnProps(25)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(26)=   "Column(4).Width=1799"
         Splits(0)._ColumnProps(27)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(4)._WidthInPix=1720"
         Splits(0)._ColumnProps(29)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(30)=   "Column(4)._ColStyle=8193"
         Splits(0)._ColumnProps(31)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(32)=   "Column(5).Width=6006"
         Splits(0)._ColumnProps(33)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(34)=   "Column(5)._WidthInPix=5927"
         Splits(0)._ColumnProps(35)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(36)=   "Column(5)._ColStyle=256"
         Splits(0)._ColumnProps(37)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(38)=   "Column(5).Order=6"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=67,.parent=2,.namedParent=69"
         _StyleDefs(21)  =   "FilterBarStyle:id=70,.parent=1,.namedParent=72"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=68,.parent=67"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=71,.parent=70"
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
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=66,.parent=37,.alignment=0,.wraptext=-1,.locked=0"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=38,.alignment=0"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=41"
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
         _StyleDefs(75)  =   "Named:id=69:RecordSelector"
         _StyleDefs(76)  =   ":id=69,.parent=30"
         _StyleDefs(77)  =   "Named:id=72:FilterBar"
         _StyleDefs(78)  =   ":id=72,.parent=29"
      End
   End
End
Attribute VB_Name = "frmShows"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public dDate As Date
Private rs_Shows As ADODB.Recordset
'Private db As DAO.Database
Private sNAmes As Variant
Private DataChanged As Boolean
'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long, savebm As Variant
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
        savebm = rs_Shows.Bookmark
        On Error GoTo err_handler
        
        rs_Shows.AbsolutePosition = index
        fNAME = sNAmes(Col)
        
        Select Case Col
          Case 0
            GetUserData = Format(rs_Shows.Fields(fNAME), "DD-Mmm-YYYY")
          Case 2, 3
            Set fld = rs_Shows.Fields(fNAME)
            X = cu.getX(stbl, fld.Name, fld.value)
            GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
          Case Else
            GetUserData = rs_Shows.Fields(fNAME)
        End Select
        
    End If
    
    On Error Resume Next
    rs_Shows.Bookmark = savebm
    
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
'
' Top_Depth
  Set fld = rs_Shows.Fields("Top_Depth")
  sCap = frmShowsAE.lblTopDepth.Caption
  frmShowsAE.lblTopDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
    & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Bottom_Depth
  Set fld = rs_Shows.Fields("Bottom_Depth")
  sCap = frmShowsAE.lblBottomDepth.Caption
  frmShowsAE.lblBottomDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
    & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
        
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendCaptionInfo"
  Resume Next 'exit_sub
  
End Sub
Private Sub HandleEmptyGrid()
On Error GoTo err_handler

    ' Handles the "empty grid = show add/edit form"
     ' Force an addnew if no records present
    
    Dim i As Integer
        ' Only called if the form is on the screen(ie. not if called in initialisation)
    If (rs_Shows.RecordCount = 0) And _
            (frmShows.Visible) Then
      If bWriteOK Then
        If (MsgBox("There are no Show intervals. Add one?", vbYesNo, "No intervals") = vbYes) Then
           btnAdd_Click
           'SendKeys "~"
        Else
           'btnOK.SetFocus
           'SendKeys "~"
        End If
      Else
        MsgBox "There are no show intervals.", vbOKOnly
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
  Dim savemaxrow As Long
  Dim savemaxcol As Integer
  Dim X As Variant
    
  ShowStatus ("Adding new Show interval...")
  lCurrentReport = frmMorning.lCurrentReport

' Create a new interval
  If rs_Shows.RecordCount = 0 Then
    lNewSeq = 1
  Else
' Get the next sequence number
    rs_Shows.Sort = "Seq ASC"
    rs_Shows.MoveLast
    lNewSeq = rs_Shows.Fields("Seq").value + 1
    rs_Shows.Sort = "Top_Depth ASC"
  End If

' Let the edit screen edit this new interval
    savemaxrow = MaxRow
    savemaxcol = MaxCol
    Load frmShowsAE
   
    If Not (rs_Shows.RecordCount = 0) Then
      frmShowsAE.txtTopDepth.Text = rs_Shows.Fields("Bottom_Depth").value
    Else
    ' Check for last interval of previous morning report
      sSql = "SELECT MAX(MR_Shows_Table.Bottom_Depth) AS MaxDepth " _
        & "FROM (MR_Shows_Table INNER JOIN Morning_Report_Table ON " _
        & "MR_Shows_Table.MRAuto = Morning_Report_Table.MRAuto) " _
        & "WHERE (Morning_Report_Table.HoleID = " & SqlChar(Current.Well.HoleID) & ")"
        
   '  Set rsDummy = db.OpenRecordset(sSQL, dbOpenDynaset)
   '  On Error Resume Next
   '  rsDummy.MoveLast
   '  On Error GoTo err_handler
      
      Set rsDummy = New ADODB.Recordset
      rsDummy.CursorLocation = adUseClient
      RWEB_Open
      rsDummy.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsDummy.ActiveConnection = Nothing
      RWEB_Close
      If Not rsDummy.EOF Then
        frmShowsAE.txtTopDepth.Text = IIf(IsNull(rsDummy!MaxDepth), "", rsDummy!MaxDepth)
      Else
        frmShowsAE.txtTopDepth.Text = ""
      End If
      rsDummy.Close
      Set rsDummy = Nothing
    End If
    
  ' Clear text boxes
    frmShowsAE.txtMRDate.Text = Format(dDate, "dd-Mmm-yyyy")
    frmShowsAE.txtTopDepth.Text = ""
    frmShowsAE.txtBottomDepth.Text = ""
    frmShowsAE.txtPercentRange.Text = ""
    frmShowsAE.txtShow.Text = ""
    frmShowsAE.InitialiseAdd
    
'   set units labels
    SendCaptionInfo
    
    ShowStatus ("")
    frmShowsAE.Show vbModal
    
    ' if OK, save the new interval
    If frmShowsAE.Retval = ok Then
        With rs_Shows
            .AddNew
            .Fields("MRSAuto").value = CreateGUID
            .Fields("MRAuto").value = lCurrentReport
            .Fields("Report_Date").value = dDate
            .Fields("Seq").value = lNewSeq
            
        '   convert UOM
            Set fld = .Fields("Top_Depth")
            X = frmShowsAE.txtTopDepth.Text
            .Fields("Top_Depth").value = cu.storeY(stbl, fld.Name, X)
              
            Set fld = .Fields("Bottom_Depth")
            X = frmShowsAE.txtBottomDepth.Text
            .Fields("Bottom_Depth").value = cu.storeY(stbl, fld.Name, X)
               
            .Fields("Percent_Range").value = IIf(Len(frmShowsAE.txtPercentRange.Text) > 0, _
               frmShowsAE.txtPercentRange.Text, Null)
            .Fields("Shows").value = IIf(Len(frmShowsAE.txtShow.Text) > 0, _
               frmShowsAE.txtShow.Text, Null)
           
            .Update
            DataChanged = True
            DoBatchUpdate
            
        End With
        
        MaxRow = rs_Shows.RecordCount
        MaxCol = savemaxcol
        dbgShows.ReBind
     '  rs_Shows.Bookmark = rs_Shows.LastModified
        If MaxRow > 0 Then
          rs_Shows.MoveLast
          dbgShows.Bookmark = MakeBookmark(rs_Shows.AbsolutePosition)
        End If
        
        btnEdit.Enabled = bWriteOK And rs_Shows.RecordCount > 0
        btnDelete.Enabled = bWriteOK And rs_Shows.RecordCount > 0
        
    End If
    
    Unload frmShowsAE
   
exit_sub:
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnAdd_Click"
   Resume Next 'exit_sub
          
End Sub
Private Sub btnDelete_Click()
    Dim sMsg As String
    Dim i As Integer
    Dim rpos As Long
  
    If (rs_Shows.RecordCount > 0) Then
      sMsg = "Delete this Show interval?"
      If (MsgBox(sMsg, vbOKCancel, "Interval Delete") = vbOK) Then
      ' Delete the interval
        rpos = rs_Shows.AbsolutePosition
        rs_Shows.Delete
        DataChanged = True
        DoBatchUpdate
        MaxRow = rs_Shows.RecordCount
        dbgShows.ReBind
        If MaxRow > 0 Then
          If MaxRow < rpos Then
            rs_Shows.MoveLast
            dbgShows.Bookmark = MakeBookmark(rs_Shows.AbsolutePosition)
          Else
            dbgShows.ApproxCount = MaxRow
          End If
        End If
        btnEdit.Enabled = bWriteOK And rs_Shows.RecordCount > 0
        btnDelete.Enabled = bWriteOK And rs_Shows.RecordCount > 0
        HandleEmptyGrid
      End If
    End If
    
   
exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
   Resume exit_sub
              
End Sub
Private Sub btnEdit_Click()
On Error GoTo err_handler

   'Dim lNewSeq As Long
    Dim i As Integer
    Dim savemaxrow As Long
    Dim savemaxcol As Integer
    Dim bm As Variant
    Dim X As Variant
    
    savemaxrow = MaxRow
    savemaxcol = MaxCol
    
    ShowStatus ("Loading interval...")
    Load frmShowsAE
        
  ' Send the current interval info
    With frmShowsAE
      .txtMRDate.Text = IIf(IsNull(rs_Shows.Fields("Report_Date").value), _
        "", Format(rs_Shows.Fields("Report_Date").value, "dd-Mmm-yyyy"))
        
    ' convert depths into output display units
      Set fld = rs_Shows.Fields("Top_Depth")
      X = cu.getX(stbl, fld.Name, fld.value)
      .txtTopDepth = Format(X, "0.00")
      
      Set fld = rs_Shows.Fields("Bottom_Depth")
      X = cu.getX(stbl, fld.Name, fld.value)
      .txtBottomDepth = Format(X, "0.00")
       
      .txtPercentRange.Text = Field2Text(rs_Shows.Fields("Percent_Range").value)
      .txtShow.Text = Field2Text(rs_Shows.Fields("Shows").value)
      .InitialiseEdit
    End With
    
    SendCaptionInfo
    
    
    ShowStatus ("")
    frmShowsAE.Show vbModal
    MaxRow = savemaxrow
    MaxCol = savemaxcol
    
    If frmShowsAE.Retval = ok Then
       'rs_Shows.Edit
      ' Receive the current interval info, already validated
        With rs_Shows
            
        '   convert UOM
            If frmShowsAE.txtTopDepth.DataChanged Then
                Set fld = .Fields("Top_Depth")
                X = frmShowsAE.txtTopDepth.Text
                .Fields("Top_Depth").value = cu.storeY(stbl, fld.Name, X)
                DataChanged = True
            End If
            If frmShowsAE.txtBottomDepth.DataChanged Then
                Set fld = .Fields("Bottom_Depth")
                X = frmShowsAE.txtBottomDepth.Text
                .Fields("Bottom_Depth").value = cu.storeY(stbl, fld.Name, X)
                DataChanged = True
            End If
            If frmShowsAE.txtPercentRange.DataChanged Then
                .Fields("Percent_Range").value = frmShowsAE.txtPercentRange.Text
                DataChanged = True
            End If
            If frmShowsAE.txtShow.DataChanged Then
                .Fields("Shows").value = frmShowsAE.txtShow.Text
                DataChanged = True
            End If
        End With
        
        If DataChanged Then
          rs_Shows.Update
          DoBatchUpdate
          bm = rs_Shows.Bookmark
          dbgShows.ReBind
          If MaxRow > 0 Then
            rs_Shows.Bookmark = bm
            dbgShows.Bookmark = MakeBookmark(rs_Shows.AbsolutePosition)
          End If
        End If
    End If
    
    Unload frmShowsAE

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
   
   sExportFileName = "6AM_Shows"
   Call ConvertGridToExcel(Me, dbgShows, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub dbgShows_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo err_handler
  
  Dim rpos As Long
      
  rpos = IndexFromBookmark(dbgShows.GetBookmark(0), 0)
    
  If rpos >= abs_Start Then _
    rs_Shows.AbsolutePosition = rpos


exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgShows_RowColChange"
   Resume exit_sub
  
End Sub
Private Sub dbgShows_SelChange(Cancel As Integer)
On Error GoTo err_handler
  
  Dim rpos As Long
      
  rpos = IndexFromBookmark(dbgShows.GetBookmark(0), 0)
    
  If rpos >= abs_Start Then _
    rs_Shows.AbsolutePosition = rpos


exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgShows_SelChange"
   Resume exit_sub
  
End Sub

Private Sub dbgShows_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    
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
    
'   Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
'   Set the approximate scroll bar position. Only
'   nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
              ApproximatePosition = NewPosition
       dbgShows.ApproxCount = MaxRow
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgShows_UnboundReadDataEx"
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
  stbl = "MR_Shows_Table"


  
  lCurrentReport = frmMorning.lCurrentReport
  DataChanged = False

' Datasource Initialisation
  sSql = "SELECT MR_Shows_Table.MRSAuto, MR_Shows_Table.MRAuto, MR_Shows_Table.Report_Date, " _
    & "MR_Shows_Table.Seq, MR_Shows_Table.Top_Depth, " _
    & "MR_Shows_Table.Bottom_Depth , MR_Shows_Table.Percent_Range, " _
    & "MR_Shows_Table.Shows FROM MR_Shows_Table WHERE " _
    & "MR_Shows_Table.MRAuto = " & SqlChar(lCurrentReport) _
    & "ORDER BY MR_Shows_Table.Top_Depth"
    
  'Set db = OpenDatabase(sdbpathname)
  'Set rs_Shows = db.OpenRecordset(sSQL, dbOpenDynaset)
  
  sNAmes = Array("Report_Date", "Seq", "Top_Depth", _
    "Bottom_Depth", "Percent_Range", "Shows")
    
  'On Error Resume Next
  'rs_Shows.MoveLast
  'On Error GoTo err_handler
     
  Set rs_Shows = New ADODB.Recordset
  rs_Shows.CursorLocation = adUseClient
  RWEB_Open
  rs_Shows.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_Shows.Properties("Update Criteria") = adCriteriaKey
  Set rs_Shows.ActiveConnection = Nothing
  rs_Shows("Seq").Properties("Optimize") = True
  rs_Shows("Top_Depth").Properties("Optimize") = True
  
  RWEB_Close
     
' setup grid
'
' set units labels on grid-column headings
'
' Top_Depth
  Set fld = rs_Shows.Fields("Top_Depth")
  sCap = dbgShows.Columns(2).Caption
  dbgShows.Columns(2).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Bottom_Depth
  Set fld = rs_Shows.Fields("Bottom_Depth")
  sCap = dbgShows.Columns(3).Caption
  dbgShows.Columns(3).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)

  MaxCol = 6
  MaxRow = rs_Shows.RecordCount
  dbgShows.ReBind
  If MaxRow > 0 Then
    rs_Shows.MoveLast
    dbgShows.Bookmark = MakeBookmark(rs_Shows.AbsolutePosition)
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
   Resume exit_sub
      
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next
If Not rs_Shows Is Nothing Then
  rs_Shows.Close
  Set rs_Shows = Nothing
End If

'db.Close
'Set db = Nothing

End Sub
Private Sub DoBatchUpdate()

  On Error GoTo err_handler
  
  If DataChanged Then
    RWEB_Open
    Set rs_Shows.ActiveConnection = cnRweb
    rs_Shows.UpdateBatch
    Set rs_Shows.ActiveConnection = Nothing
    RWEB_Close
    DataChanged = False
  End If
  
exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
  Resume exit_sub
  
End Sub

