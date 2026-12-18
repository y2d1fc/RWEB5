VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmInterval 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "View Intervals"
   ClientHeight    =   5295
   ClientLeft      =   615
   ClientTop       =   1515
   ClientWidth     =   11010
   ControlBox      =   0   'False
   HelpContextID   =   52
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5295
   ScaleWidth      =   11010
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   9075
      MaskColor       =   &H00FF00FF&
      Picture         =   "INTERVAL.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4830
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   2880
      TabIndex        =   4
      Top             =   4830
      Width           =   1095
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit"
      Height          =   375
      Left            =   1560
      TabIndex        =   3
      Top             =   4830
      Width           =   1095
   End
   Begin VB.CommandButton btnAddNew 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   4830
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      Caption         =   "Interval Selection"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4605
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   10785
      Begin TrueDBGrid80.TDBGrid dbgInterval 
         Height          =   4245
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   10545
         _ExtentX        =   18600
         _ExtentY        =   7488
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Top Depth (x MDRT)"
         Columns(0).DataField=   "Top Depth"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Bottom Depth (x MDRT)"
         Columns(1).DataField=   "Bottom Depth"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "ROP Min (x)"
         Columns(2).DataField=   "ROP Min"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "ROP Max (x)"
         Columns(3).DataField=   "ROP Max"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "ROP Average (x)"
         Columns(4).DataField=   "ROP Average"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Comments"
         Columns(5).DataField=   "Comments"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Top Depth (x TVDSS)"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Bottom Depth (x TVDSS)"
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   8
         Splits(0)._UserFlags=   0
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=8"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1826"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1746"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8193"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1905"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1826"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8193"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=3"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=1535"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1455"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8193"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=5"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=1667"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=1588"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=8193"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=6"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=1931"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=1852"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=8193"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=7"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=6482"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=6403"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=8448"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=8"
         Splits(0)._ColumnProps(37)=   "Column(6).Width=1799"
         Splits(0)._ColumnProps(38)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(6)._WidthInPix=1720"
         Splits(0)._ColumnProps(40)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(41)=   "Column(6)._ColStyle=1"
         Splits(0)._ColumnProps(42)=   "Column(6).Order=2"
         Splits(0)._ColumnProps(43)=   "Column(7).Width=1905"
         Splits(0)._ColumnProps(44)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(7)._WidthInPix=1826"
         Splits(0)._ColumnProps(46)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(7)._ColStyle=1"
         Splits(0)._ColumnProps(48)=   "Column(7).Order=4"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=111,.parent=2,.namedParent=113"
         _StyleDefs(21)  =   "FilterBarStyle:id=114,.parent=1,.namedParent=116"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=112,.parent=111"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=115,.parent=114"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=78,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=75,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=76,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=77,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=82,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=79,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=80,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=81,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=86,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=83,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=84,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=85,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=90,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=87,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=88,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=89,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=94,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=91,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=92,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=93,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=102,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=99,.parent=38,.alignment=0"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=100,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=101,.parent=41"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=106,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=103,.parent=38,.alignment=3"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=104,.parent=39,.alignment=3"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=105,.parent=41"
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=110,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=107,.parent=38,.alignment=3"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=108,.parent=39,.alignment=3"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=109,.parent=41"
         _StyleDefs(66)  =   "Named:id=29:Normal"
         _StyleDefs(67)  =   ":id=29,.parent=0"
         _StyleDefs(68)  =   "Named:id=30:Heading"
         _StyleDefs(69)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(70)  =   ":id=30,.wraptext=-1"
         _StyleDefs(71)  =   "Named:id=31:Footing"
         _StyleDefs(72)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(73)  =   "Named:id=32:Selected"
         _StyleDefs(74)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(75)  =   "Named:id=33:Caption"
         _StyleDefs(76)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(77)  =   "Named:id=34:HighlightRow"
         _StyleDefs(78)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(79)  =   "Named:id=35:EvenRow"
         _StyleDefs(80)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(81)  =   "Named:id=36:OddRow"
         _StyleDefs(82)  =   ":id=36,.parent=29"
         _StyleDefs(83)  =   "Named:id=113:RecordSelector"
         _StyleDefs(84)  =   ":id=113,.parent=30"
         _StyleDefs(85)  =   "Named:id=116:FilterBar"
         _StyleDefs(86)  =   ":id=116,.parent=29"
      End
   End
   Begin VB.CommandButton btnOK 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   375
      Left            =   9690
      TabIndex        =   0
      Top             =   4830
      Width           =   1095
   End
End
Attribute VB_Name = "frmInterval"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 52
Option Explicit

Public dDate As Date

Private rs_Interval As ADODB.Recordset
Private DataChanged As Boolean
Private sNAmes As Variant

'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
Private Sub SendCaptionInfo()
Dim sCap As String
Dim i As Integer
Dim fNAME As String
    
   On Error GoTo err_handler
    
   'Send the current caption information to the Add/Edit screen
     
   For i = 1 To 5
      fNAME = sNAmes(i)
      Set fld = rs_Interval.Fields(fNAME)
      sCap = frmIntervalAE.Label1(i).Caption
    
      'If i = 1 Or i = 2 Then
         frmIntervalAE.Label1(i).Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, fld.Name))
      'Else
      '   frmIntervalAE.Label1(i).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
      '      & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      'End If
   Next
    
   sCap = frmIntervalAE.Label1(8).Caption
   sCap = Replace(sCap, "(x", "(" & cu.Label(stbl, "Top_Depth_TVD"))
   sCap = Replace(sCap, "TVDSS", "TVD" & Current.Well.ElevationCode)
   frmIntervalAE.Label1(8).Caption = sCap
   
   sCap = frmIntervalAE.Label1(9).Caption
   sCap = Replace(sCap, "(x", "(" & cu.Label(stbl, "Bottom_Depth_TVD"))
   sCap = Replace(sCap, "TVDSS", "TVD" & Current.Well.ElevationCode)
   frmIntervalAE.Label1(9).Caption = sCap

exit_sub:
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".SendCaptionInfo"
   Resume Next 'exit_sub
  
End Sub

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    Dim index As Long
    Dim bm As Variant
    Dim fNAME As Variant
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
        bm = rs_Interval.Bookmark
        On Error GoTo err_handler
        
        rs_Interval.AbsolutePosition = index
          
        Select Case Col
            Case 0
              fNAME = sNAmes(Col + 1)
              Set fld = rs_Interval.Fields(fNAME)
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 1
              fNAME = sNAmes(Col + 1)
              Set fld = rs_Interval.Fields(fNAME)
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 2
              fNAME = sNAmes(Col + 1)
              Set fld = rs_Interval.Fields(fNAME)
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 3
              fNAME = sNAmes(Col + 1)
              Set fld = rs_Interval.Fields(fNAME)
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 4
              fNAME = sNAmes(Col + 1)
              Set fld = rs_Interval.Fields(fNAME)
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 5
              fNAME = sNAmes(Col + 2)
              GetUserData = rs_Interval.Fields(fNAME).value
            
            Case 6   'Top_Depth_TVD
              fNAME = sNAmes(Col + 2)
              Set fld = rs_Interval.Fields(fNAME)
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            
            Case 7   'Bottom_Depth_TVD
              fNAME = sNAmes(Col + 2)
              Set fld = rs_Interval.Fields(fNAME)
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rs_Interval.Bookmark = bm
        
    End If
    
exit_function:
  Exit Function
  
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
      'Resume exit_function
      Unload Me
      Exit Function
   End If
   Resume exit_function
End Function
  
Private Sub CheckForInterval()
    
    On Error Resume Next
    If rs_Interval.RecordCount = 0 Then
        btnEdit.Enabled = False
        btnDelete.Enabled = False
    Else
        btnEdit.Enabled = True
        btnDelete.Enabled = bWriteOK
    End If
    
End Sub

Private Sub HandleEmptyGrid()
On Error GoTo err_handler

    ' Handles the "empty grid = show add/edit form"
    '     design philosophy
    ' Force an addnew if no records present
   
    Dim i As Integer
    
    ' Only called if the form is on the screen
    ' (ie. not if called in initialisation)
    If (rs_Interval.RecordCount = 0) And _
            (frmInterval.Visible) Then
       If bWriteOK Then
          ' We'll prompt the user
            If (MsgBox("There are no intervals. Add one?", vbYesNo, "No intervals") = vbYes) Then
                btnAddNew_Click
                'SendKeys "~"
            Else
                'btnOK.SetFocus
                'SendKeys "~"
            End If
        Else
          MsgBox "There are no intervals", vbOKOnly
          btnOK_Click
        End If
    End If

exit_sub:
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
  Resume exit_sub
      
End Sub



Private Sub btnAddNew_Click()
On Error GoTo err_handler

    Dim rs As ADODB.Recordset
    Dim savemaxrow As Long
    Dim savemaxcol As Integer
    Dim lCurrentReport As String
    Dim fNAME As String
    Dim sSql As String, i As Integer
    Dim X As Variant
    Dim fld As ADODB.Field
        
    ShowStatus ("Adding new interval...")
      
    lCurrentReport = frmMorning.lCurrentReport
    savemaxrow = MaxRow
    savemaxcol = MaxCol
  
  
  ' Let the edit screen edit this new interval
    Load frmIntervalAE
    
    
    
    '*********************************************************************
    ' Add Last Depth of previous interval - Modified By PB on the 22/6/97.
    ' This section searches for the last interval of the current recordset
    ' and defaults the Top_Depth of the new interval with the Bottom_Depth
    ' of the previous interval.  If no intervals exist, then search for
    ' last interval of previous report.  If no reports then enter a blank.
    If Not (rs_Interval.RecordCount = 0) Then
        Set fld = rs_Interval.Fields("Bottom_Depth")
        X = cu.getX(stbl, fld.Name, fld.value)
        frmIntervalAE.txtInt(1).Text = Format(X, "0.00")
    Else
        'Check for last interval of previous morning report
        'Set dbDummy = Workspaces(0).OpenDatabase(sDBPathName)
        'sSQL = "SELECT * FROM Interval_Table " _
        '       & "WHERE [Well Sequence] = " & Str$(WellID) _
        '       & " ORDER BY [Date],[Sequence]"
        'Set rsDummy = db.OpenRecordset(sSQL, dbOpenDynaset)
        'On Error Resume Next
        'rsDummy.MoveLast
        
        sSql = "SELECT Max(Interval_Table.Bottom_Depth) as MaxOfDepth " _
          & "FROM  (Interval_Table INNER JOIN Morning_Report_Table ON " _
          & "Interval_Table.MRAuto = Morning_Report_Table.MRAuto) " _
          & "WHERE  (Morning_Report_Table.HoleID = " & SqlChar(Current.Well.HoleID) & ")"
          
        Set rs = New ADODB.Recordset
        rs.CursorLocation = adUseClient
        RWEB_Open
        rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
        Set rs.ActiveConnection = Nothing
        RWEB_Close
        
        If rs.RecordCount <> 0 Then
            Set fld = rs.Fields("MaxOfDepth")
            X = cu.getX(stbl, "Bottom_Depth", fld.value)
            frmIntervalAE.txtInt(1).Text = Format(X, "0.00")
        Else
            frmIntervalAE.txtInt(1).Text = ""
        End If
         
        rs.Close
        Set rs = Nothing
        
    End If
    '*********************************************************************
    
    
    
    ' Clear text boxes
    For i = 2 To 9
        frmIntervalAE.txtInt(i).Text = ""
    Next i
    
'   annotate units labels
    SendCaptionInfo
    
    frmIntervalAE.InitialiseAdd
    ShowStatus ("")
    frmIntervalAE.Show vbModal
    
   'Restore DataGrid size
   MaxRow = savemaxrow
   MaxCol = savemaxcol
    
    ' if OK, save the new interval
    If frmIntervalAE.Retval = ok Then
      With rs_Interval
        .AddNew
        
        .Fields("ITAuto").value = CreateGUID
        
    '   .Fields("Well Sequence").Value = WellID
        ![mrAuto] = lCurrentReport
        ![Int_Date] = dDate
        .Fields("ReportSequence").value = frmMorning.dReportNumber
    '   ![Sequence] = lNewSeq
    
      ' Receive the current interval info, already validated
      With frmIntervalAE
        For i = 1 To 9
          fNAME = sNAmes(i)
          If i > 5 And i < 8 Then
                If .txtInt(i).DataChanged Then
                  rs_Interval.Fields(fNAME) = IIf(Len(frmIntervalAE.txtInt(i)) > 0, _
                    frmIntervalAE.txtInt(i), Null)
                    DataChanged = True
                End If
           Else
'            convert units of measure
                If .txtInt(i).DataChanged Then
                    Set fld = rs_Interval.Fields(fNAME)
                    X = frmIntervalAE.txtInt(i)
                    rs_Interval.Fields(fNAME).value = cu.storeY(stbl, fld.Name, X)
                    DataChanged = True
                 End If
           End If
        Next i
       End With
      End With
      rs_Interval.Update
      DoBatchUpdate
      MaxCol = savemaxcol
      MaxRow = rs_Interval.RecordCount
      dbgInterval.ReBind
    ' rs_Interval.Bookmark = rs_Interval.LastModified
      If rs_Interval.RecordCount > 0 Then
        rs_Interval.MoveLast
        dbgInterval.Bookmark = MakeBookmark(rs_Interval.AbsolutePosition)
      End If
    End If
    CheckForInterval
    HandleEmptyGrid
    Unload frmIntervalAE
      
exit_sub:
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnAddNew_Click"
  Resume Next 'exit_sub
      
End Sub

Private Sub btnEdit_Click()
On Error GoTo err_handler

    Dim lNewSeq As Long
    Dim i As Integer
    Dim fNAME As String
    Dim savemaxrow As Long
    Dim savemaxcol As Integer
    Dim bm As Variant
    Dim X As Variant
    
   
    ShowStatus ("Loading interval...")
    savemaxrow = MaxRow
    savemaxcol = MaxCol
    
    Load frmIntervalAE
    
  ' send units-label captions
    SendCaptionInfo
       
  ' Send the current interval info
    For i = 1 To 9
      fNAME = sNAmes(i)
      If i > 5 And i < 8 Then
        frmIntervalAE.txtInt(i).Text = _
          Field2Text(rs_Interval.Fields(fNAME).value)
      Else
    '   convert depths into output display units
        Set fld = rs_Interval.Fields(fNAME)
        X = cu.getX(stbl, fld.Name, fld.value)
        frmIntervalAE.txtInt(i).Text = Format(X, "0.00")
      End If
    Next i
    
    frmIntervalAE.InitialiseEdit
    ShowStatus ("")
    frmIntervalAE.Show vbModal
    
   'Restore DataGrid size
   MaxRow = savemaxrow
   MaxCol = savemaxcol
    
    bm = rs_Interval.Bookmark
    If frmIntervalAE.Retval = ok Then
      ' rs_Interval.Edit
      With frmIntervalAE
      ' Receive the current interval info, already validated
        DataChanged = False
        For i = 1 To 9
          fNAME = sNAmes(i)
          If i > 5 And i < 8 Then
            If .txtInt(i).DataChanged Then
                rs_Interval.Fields(fNAME) = IIf(Len(frmIntervalAE.txtInt(i)) > 0, _
                  frmIntervalAE.txtInt(i), Null)
                  DataChanged = True
            End If
           Else
'            convert units of measure
            If .txtInt(i).DataChanged Then
                Set fld = rs_Interval.Fields(fNAME)
                X = frmIntervalAE.txtInt(i)
                rs_Interval.Fields(fNAME).value = cu.storeY(stbl, fld.Name, X)
                DataChanged = True
            End If
           End If
        Next i
      End With
    
      If DataChanged Then
        rs_Interval.Update
        DoBatchUpdate
        MaxRow = savemaxrow
        MaxCol = savemaxcol
        dbgInterval.ReBind
        If MaxRow > 0 Then
          rs_Interval.Bookmark = bm
          dbgInterval.Bookmark = MakeBookmark(rs_Interval.AbsolutePosition)
        End If
      End If
    
    End If
    
    
       
    Unload frmIntervalAE
    
exit_sub:
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnEdit_Click"
  Resume exit_sub
      
    
End Sub

Private Sub btnDelete_Click()
Dim sMsg As String
'Dim i As Integer
Dim lErr As Long
Dim sErr As String
Dim bInTrans As Boolean
Dim rpos As Long

    On Error GoTo err_handler
    
    sMsg = "Delete this interval?"
    If (MsgBox(sMsg, vbQuestion + vbOKCancel, "Interval Delete") = vbOK) Then
      ' Delete the interval
        
        rpos = rs_Interval.AbsolutePosition
        
        RWEB_Open
        Set rs_Interval.ActiveConnection = cnRweb
        rs_Interval.UpdateBatch
        
        cnRweb.BeginTrans
        bInTrans = True
        
         If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
            NavDeleteForeignKey "Interval_Table", "ITAuto", 0, False, False
         End If
         
        rs_Interval.Delete
        rs_Interval.UpdateBatch
        
    
        cnRweb.CommitTrans
        bInTrans = False
        
        DataChanged = False
      
        Set rs_Interval.ActiveConnection = Nothing
        RWEB_Close
        
        MaxRow = rs_Interval.RecordCount
        dbgInterval.ReBind
        If MaxRow > 0 Then
          If MaxRow < rpos Then
            rs_Interval.MoveLast
            dbgInterval.Bookmark = MakeBookmark(rs_Interval.AbsolutePosition)
          Else
            dbgInterval.ApproxCount = MaxRow
          End If
        End If
        CheckForInterval
        HandleEmptyGrid
    End If
    
exit_sub:
    
    Exit Sub
    
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    If bInTrans Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    
    LogError lErr, sErr, Me.Name & ".btnDelete_Click"
    Resume Next 'exit_sub
  
End Sub


Private Sub btnOK_Click()
    
    DoBatchUpdate
    Unload Me
    
exit_sub:
    Exit Sub
        
End Sub


Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "6AM_Intervals"
   Call ConvertGridToExcel(Me, dbgInterval, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub dbgInterval_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim rpos As Long
  
   On Error GoTo err_handler
    
   rpos = IndexFromBookmark(dbgInterval.GetBookmark(0), 0)
    
   If rpos >= abs_Start Then rs_Interval.AbsolutePosition = rpos
      
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgInterval_RowColChange"
    Resume exit_sub
       
End Sub


Private Sub dbgInterval_SelChange(Cancel As Integer)
   Dim rpos As Long
  
   On Error GoTo err_handler
    
   rpos = IndexFromBookmark(dbgInterval.GetBookmark(0), 0)
    
   If rpos >= abs_Start Then rs_Interval.AbsolutePosition = rpos
       
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgInterval_SelChange"
    Resume exit_sub
        
End Sub


Private Sub dbgInterval_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
     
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
    If NewPosition >= 0 Then ApproximatePosition = NewPosition
      dbgInterval.ApproxCount = MaxRow
      
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgInterval_UnboundReadDataEx"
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

Dim i As Integer
Dim lCurrentReport As String
Dim sSql As String
Dim sCap As String
    
    On Error GoTo err_handler
   
   FontFormControls Me

    DataChanged = False
  ' set units conversion object
    Set cu = frmMorningDate.cu
    stbl = "Interval_Table"

    sNAmes = Array("", "Top_Depth", "Bottom_Depth", "ROP_Min", "ROP_Max", "ROP_Average", _
        "Descriptions", "Comments", "Top_Depth_TVD", "Bottom_Depth_TVD")
    
    
  ' Datasource Initialisation
    lCurrentReport = frmMorning.lCurrentReport
    sSql = "SELECT Top_Depth, Bottom_Depth, ROP_Min, ROP_Max, [Int_Date], [MRAuto], " _
        & " [ReportSequence], ROP_Average, [Comments], [Descriptions], ITAuto " _
        & " ,Top_Depth_TVD, Bottom_Depth_TVD " _
        & " FROM Interval_Table " _
        & " WHERE MRAuto = " & SqlChar(lCurrentReport) _
        & " ORDER BY Top_Depth"

    Set rs_Interval = New ADODB.Recordset
    RWEB_Open
    rs_Interval.CursorLocation = adUseClient
    rs_Interval.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_Interval.Properties("Update Criteria") = adCriteriaKey
    Set rs_Interval.ActiveConnection = Nothing
    RWEB_Close
      
'
'   set units labels on grid-column headings
'
'   Top_Depth
    Set fld = rs_Interval.Fields("Top_Depth")
    sCap = dbgInterval.Columns(0).Caption
    'dbgInterval.Columns(0).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    dbgInterval.Columns(0).Caption = Replace(sCap, " (x", vbCr & "(" & cu.Label(stbl, fld.Name))
      
'   Bottom_Depth
    Set fld = rs_Interval.Fields("Bottom_Depth")
    sCap = dbgInterval.Columns(1).Caption
    'dbgInterval.Columns(1).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    dbgInterval.Columns(1).Caption = Replace(sCap, " (x", vbCr & "(" & cu.Label(stbl, fld.Name))
      
'   ROP_Min
    Set fld = rs_Interval.Fields("ROP_Min")
    sCap = dbgInterval.Columns(2).Caption
    'dbgInterval.Columns(2).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    dbgInterval.Columns(2).Caption = Replace(sCap, " (x", vbCr & "(" & cu.Label(stbl, fld.Name))
      
'   ROP_Max
    Set fld = rs_Interval.Fields("ROP_Max")
    sCap = dbgInterval.Columns(3).Caption
    'dbgInterval.Columns(3).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    dbgInterval.Columns(3).Caption = Replace(sCap, " (x", vbCr & "(" & cu.Label(stbl, fld.Name))
            
'   ROP_Average
    Set fld = rs_Interval.Fields("ROP_Average")
    sCap = dbgInterval.Columns(4).Caption
    'dbgInterval.Columns(4).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    dbgInterval.Columns(4).Caption = Replace(sCap, " (x", vbCr & "(" & cu.Label(stbl, fld.Name))
      
'   Top_Depth_TVD
    Set fld = rs_Interval.Fields("Top_Depth_TVD")
    sCap = dbgInterval.Columns(6).Caption
    sCap = Replace(sCap, " (x", vbCr & "(" & cu.Label(stbl, fld.Name))
    sCap = Replace(sCap, "TVDSS", "TVD" & Current.Well.ElevationCode)
    dbgInterval.Columns(6).Caption = sCap
      
'   Bottom_Depth_TVD
    Set fld = rs_Interval.Fields("Bottom_Depth")
    sCap = dbgInterval.Columns(7).Caption
    sCap = Replace(sCap, " (x", vbCr & "(" & cu.Label(stbl, fld.Name))
    sCap = Replace(sCap, "TVDSS", "TVD" & Current.Well.ElevationCode)
    dbgInterval.Columns(7).Caption = sCap
      
'   setup grid
    MaxRow = rs_Interval.RecordCount
    MaxCol = 8 '6
    dbgInterval.ReBind
    If MaxRow > 0 Then
      rs_Interval.MoveLast
      dbgInterval.Bookmark = MakeBookmark(rs_Interval.AbsolutePosition)
    End If
    
'   set edit buttons
    CheckForInterval
    btnAddNew.Enabled = bWriteOK
    
   If Not bWriteOK Then
      btnEdit.Caption = "&View..."
   End If
    'xCentre Me
    
exit_sub:
    ReleaseObject rs_Interval.ActiveConnection
    RWEB_Close
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
 
End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  If Not rs_Interval Is Nothing Then
    rs_Interval.Close
    Set rs_Interval = Nothing
  End If
  
' db.Close
' Set db = Nothing
  
End Sub

Private Sub DoBatchUpdate()

  On Error GoTo err_handler
  
  If DataChanged Then
    RWEB_Open
    Set rs_Interval.ActiveConnection = cnRweb
    rs_Interval.UpdateBatch
    Set rs_Interval.ActiveConnection = Nothing
    RWEB_Close
    DataChanged = False
  End If
    
exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
  Resume exit_sub
  
End Sub

