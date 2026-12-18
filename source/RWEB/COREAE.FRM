VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmCoreAddEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Coring"
   ClientHeight    =   6900
   ClientLeft      =   315
   ClientTop       =   840
   ClientWidth     =   11055
   ControlBox      =   0   'False
   HelpContextID   =   6
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6900
   ScaleWidth      =   11055
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnBitInfo 
      Caption         =   "Hole Data from Bit Run..."
      Height          =   375
      Left            =   2700
      TabIndex        =   22
      Top             =   6450
      Width           =   2085
   End
   Begin TrueDBGrid80.TDBGrid tdbgFormation 
      Height          =   2085
      Left            =   2280
      TabIndex        =   47
      Top             =   840
      Visible         =   0   'False
      Width           =   8355
      _ExtentX        =   14737
      _ExtentY        =   3678
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Formation"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Actual MD"
      Columns(2).DataField=   ""
      Columns(2).NumberFormat=   "0.0"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Actual TVD"
      Columns(3).DataField=   ""
      Columns(3).NumberFormat=   "0.0"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Picks Based On"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Comments"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "User Set"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   8
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   953
      Splits(0).ScrollBars=   2
      Splits(0).DividerColor=   15790320
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=8"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2593"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2514"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(12)=   "Column(2).Width=1826"
      Splits(0)._ColumnProps(13)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(14)=   "Column(2)._WidthInPix=1746"
      Splits(0)._ColumnProps(15)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(16)=   "Column(2).Order=4"
      Splits(0)._ColumnProps(17)=   "Column(3).Width=1773"
      Splits(0)._ColumnProps(18)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(3)._WidthInPix=1693"
      Splits(0)._ColumnProps(20)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(3).Order=5"
      Splits(0)._ColumnProps(22)=   "Column(4).Width=2408"
      Splits(0)._ColumnProps(23)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(4)._WidthInPix=2328"
      Splits(0)._ColumnProps(25)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(4).Order=6"
      Splits(0)._ColumnProps(27)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(28)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(29)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(30)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(31)=   "Column(5).Order=7"
      Splits(0)._ColumnProps(32)=   "Column(6).Width=2566"
      Splits(0)._ColumnProps(33)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(34)=   "Column(6)._WidthInPix=2487"
      Splits(0)._ColumnProps(35)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(36)=   "Column(6).Order=3"
      Splits(0)._ColumnProps(37)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(38)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(40)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(7).AllowSizing=0"
      Splits(0)._ColumnProps(42)=   "Column(7)._ColStyle=8196"
      Splits(0)._ColumnProps(43)=   "Column(7).Visible=0"
      Splits(0)._ColumnProps(44)=   "Column(7).AllowFocus=0"
      Splits(0)._ColumnProps(45)=   "Column(7).Order=8"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
      Appearance      =   0
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   1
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
      _StyleDefs(16)  =   "RecordSelectorStyle:id=61,.parent=2,.namedParent=63"
      _StyleDefs(17)  =   "FilterBarStyle:id=64,.parent=1,.namedParent=66"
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
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=62,.parent=61"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=65,.parent=64"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=52,.parent=11"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=49,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=50,.parent=13"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=51,.parent=15"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=48,.parent=11"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=45,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=46,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=47,.parent=15"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=44,.parent=11"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=41,.parent=12"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=42,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=43,.parent=15"
      _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=40,.parent=11"
      _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=37,.parent=12"
      _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=38,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=39,.parent=15"
      _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=24,.parent=11"
      _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=21,.parent=12"
      _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=22,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=23,.parent=15"
      _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=28,.parent=11"
      _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=12"
      _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=15"
      _StyleDefs(54)  =   "Splits(0).Columns(6).Style:id=56,.parent=11"
      _StyleDefs(55)  =   "Splits(0).Columns(6).HeadingStyle:id=53,.parent=12"
      _StyleDefs(56)  =   "Splits(0).Columns(6).FooterStyle:id=54,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(6).EditorStyle:id=55,.parent=15"
      _StyleDefs(58)  =   "Splits(0).Columns(7).Style:id=60,.parent=11,.alignment=3,.locked=-1"
      _StyleDefs(59)  =   "Splits(0).Columns(7).HeadingStyle:id=57,.parent=12,.alignment=3"
      _StyleDefs(60)  =   "Splits(0).Columns(7).FooterStyle:id=58,.parent=13,.alignment=3"
      _StyleDefs(61)  =   "Splits(0).Columns(7).EditorStyle:id=59,.parent=15"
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
      _StyleDefs(79)  =   "Named:id=63:RecordSelector"
      _StyleDefs(80)  =   ":id=63,.parent=30"
      _StyleDefs(81)  =   "Named:id=66:FilterBar"
      _StyleDefs(82)  =   ":id=66,.parent=29"
   End
   Begin TrueDBGrid80.TDBGrid dbService 
      Height          =   1935
      Left            =   2280
      TabIndex        =   46
      Top             =   1410
      Visible         =   0   'False
      Width           =   4365
      _ExtentX        =   7699
      _ExtentY        =   3413
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "ContractorTypeLinkID"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Service"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Company"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   3
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   953
      Splits(0).ScrollBars=   2
      Splits(0).DividerColor=   15790320
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=3"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=3334"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=3254"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(12)=   "Column(2).Width=3334"
      Splits(0)._ColumnProps(13)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(14)=   "Column(2)._WidthInPix=3254"
      Splits(0)._ColumnProps(15)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(16)=   "Column(2).Order=3"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
      Appearance      =   0
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   1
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
      _StyleDefs(16)  =   "RecordSelectorStyle:id=53,.parent=2,.namedParent=55"
      _StyleDefs(17)  =   "FilterBarStyle:id=56,.parent=1,.namedParent=58"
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
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=54,.parent=53"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=57,.parent=56"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=52,.parent=11"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=49,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=50,.parent=13"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=51,.parent=15"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=48,.parent=11"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=45,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=46,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=47,.parent=15"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=44,.parent=11"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=41,.parent=12"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=42,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=43,.parent=15"
      _StyleDefs(42)  =   "Named:id=29:Normal"
      _StyleDefs(43)  =   ":id=29,.parent=0"
      _StyleDefs(44)  =   "Named:id=30:Heading"
      _StyleDefs(45)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(46)  =   ":id=30,.wraptext=-1"
      _StyleDefs(47)  =   "Named:id=31:Footing"
      _StyleDefs(48)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(49)  =   "Named:id=32:Selected"
      _StyleDefs(50)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(51)  =   "Named:id=33:Caption"
      _StyleDefs(52)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(53)  =   "Named:id=34:HighlightRow"
      _StyleDefs(54)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(55)  =   "Named:id=35:EvenRow"
      _StyleDefs(56)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(57)  =   "Named:id=36:OddRow"
      _StyleDefs(58)  =   ":id=36,.parent=29"
      _StyleDefs(59)  =   "Named:id=55:RecordSelector"
      _StyleDefs(60)  =   ":id=55,.parent=30"
      _StyleDefs(61)  =   "Named:id=58:FilterBar"
      _StyleDefs(62)  =   ":id=58,.parent=29"
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   7020
      TabIndex        =   24
      Top             =   6450
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   5580
      TabIndex        =   23
      Top             =   6450
      Width           =   1335
   End
   Begin VB.Frame Frame5 
      Caption         =   "Comments"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   120
      TabIndex        =   27
      Top             =   5130
      Width           =   10815
      Begin VB.TextBox txtComments 
         Height          =   735
         Left            =   2160
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   19
         Top             =   240
         Width           =   8415
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "General Comments"
         Height          =   375
         Left            =   360
         TabIndex        =   28
         Top             =   300
         Width           =   1695
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Coring"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2595
      Left            =   6030
      TabIndex        =   26
      Top             =   120
      Width           =   4935
      Begin VB.TextBox txtRecoveryLength 
         Height          =   315
         Left            =   2220
         TabIndex        =   10
         Top             =   990
         Width           =   1275
      End
      Begin VB.TextBox txtROPAvg 
         Height          =   315
         Left            =   2220
         TabIndex        =   13
         Top             =   2070
         Width           =   1275
      End
      Begin VB.TextBox txtROPMax 
         Height          =   315
         Left            =   2220
         TabIndex        =   12
         Top             =   1710
         Width           =   1275
      End
      Begin VB.TextBox txtROPMin 
         Height          =   315
         Left            =   2220
         TabIndex        =   11
         Top             =   1350
         Width           =   1275
      End
      Begin VB.TextBox txtEndDepth 
         Height          =   315
         Left            =   2220
         TabIndex        =   9
         Top             =   630
         Width           =   1275
      End
      Begin VB.TextBox txtStartDepth 
         Height          =   315
         Left            =   2220
         TabIndex        =   8
         Top             =   270
         Width           =   1275
      End
      Begin VB.Label lblROPAvg 
         Alignment       =   1  'Right Justify
         Caption         =   "ROP Avg "
         Height          =   255
         Left            =   540
         TabIndex        =   35
         Top             =   2130
         Width           =   1605
      End
      Begin VB.Label lblROPMax 
         Alignment       =   1  'Right Justify
         Caption         =   "ROP Max "
         Height          =   255
         Left            =   510
         TabIndex        =   34
         Top             =   1770
         Width           =   1605
      End
      Begin VB.Label lblROPMin 
         Alignment       =   1  'Right Justify
         Caption         =   "ROP Min "
         Height          =   255
         Left            =   510
         TabIndex        =   33
         Top             =   1410
         Width           =   1605
      End
      Begin VB.Label lblRecLength 
         Alignment       =   1  'Right Justify
         Caption         =   "Rec. Length "
         Height          =   255
         Left            =   510
         TabIndex        =   32
         Top             =   1050
         Width           =   1605
      End
      Begin VB.Label lblEndDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "End Depth  "
         Height          =   255
         Left            =   510
         TabIndex        =   31
         Top             =   690
         Width           =   1605
      End
      Begin VB.Label lblStartDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Start Depth "
         Height          =   255
         Left            =   510
         TabIndex        =   30
         Top             =   330
         Width           =   1605
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Mud Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2265
      Left            =   6000
      TabIndex        =   18
      Top             =   2790
      Width           =   4935
      Begin VB.TextBox txtMudWeight 
         Height          =   315
         Left            =   1890
         TabIndex        =   21
         Top             =   630
         Width           =   1275
      End
      Begin VB.TextBox txtMudType 
         Height          =   315
         Left            =   1890
         TabIndex        =   17
         Top             =   270
         Width           =   2835
      End
      Begin VB.Label lblMudWeight 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Wt "
         Height          =   255
         Left            =   180
         TabIndex        =   40
         Top             =   690
         Width           =   1665
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Type"
         Height          =   255
         Left            =   150
         TabIndex        =   39
         Top             =   330
         Width           =   1665
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Core Barrel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2265
      Left            =   120
      TabIndex        =   25
      Top             =   2790
      Width           =   5775
      Begin VB.TextBox txtCoreDiameter 
         Height          =   315
         Left            =   2160
         TabIndex        =   16
         Top             =   1710
         Width           =   1275
      End
      Begin VB.TextBox txtInnerBarrelType 
         Height          =   1005
         Left            =   2160
         MaxLength       =   100
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   15
         Top             =   630
         Width           =   3375
      End
      Begin VB.TextBox txtOuterBarrelLength 
         Height          =   315
         Left            =   2160
         TabIndex        =   14
         Top             =   270
         Width           =   1275
      End
      Begin VB.Label lblCoreDiameter 
         Alignment       =   1  'Right Justify
         Caption         =   "Core Diameter "
         Height          =   255
         Left            =   240
         TabIndex        =   38
         Top             =   1770
         Width           =   1905
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Inner Barrel Type"
         Height          =   255
         Left            =   750
         TabIndex        =   37
         Top             =   690
         Width           =   1365
      End
      Begin VB.Label lblOuterBarrelLength 
         Alignment       =   1  'Right Justify
         Caption         =   "Outer Barrel Length "
         Height          =   255
         Left            =   30
         TabIndex        =   36
         Top             =   330
         Width           =   2085
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "General Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2595
      Left            =   120
      TabIndex        =   20
      Top             =   120
      Width           =   5775
      Begin VB.CommandButton cmdShowService 
         Height          =   255
         Left            =   5250
         Picture         =   "COREAE.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1020
         UseMaskColor    =   -1  'True
         Width           =   255
      End
      Begin VB.CommandButton cmdShowFormation 
         Height          =   255
         Left            =   5265
         Picture         =   "COREAE.frx":0092
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   2100
         UseMaskColor    =   -1  'True
         Width           =   255
      End
      Begin VB.TextBox txtFormation 
         Height          =   315
         Left            =   2160
         TabIndex        =   6
         Top             =   2070
         Width           =   3375
      End
      Begin MSComCtl2.DTPicker dtpDate 
         Height          =   315
         Left            =   2160
         TabIndex        =   0
         Top             =   270
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   556
         _Version        =   393216
         Format          =   63569921
         CurrentDate     =   36710
      End
      Begin VB.TextBox txtBitType 
         Height          =   315
         Left            =   2160
         TabIndex        =   5
         Top             =   1710
         Width           =   3375
      End
      Begin VB.TextBox txtHoleSize 
         Height          =   315
         Left            =   2160
         TabIndex        =   4
         Top             =   1350
         Width           =   1275
      End
      Begin VB.TextBox txtCoreNumber 
         Height          =   315
         Left            =   2160
         TabIndex        =   1
         Top             =   630
         Width           =   1275
      End
      Begin VB.TextBox txtService 
         Height          =   315
         Left            =   2160
         TabIndex        =   2
         Top             =   990
         Width           =   3375
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Core Number "
         Height          =   255
         Left            =   750
         TabIndex        =   45
         Top             =   690
         Width           =   1365
      End
      Begin VB.Label lblFormation 
         Alignment       =   1  'Right Justify
         Caption         =   "Formation"
         Height          =   255
         Left            =   750
         TabIndex        =   44
         Top             =   2130
         Width           =   1365
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         Caption         =   "Bit Type "
         Height          =   255
         Left            =   780
         TabIndex        =   43
         Top             =   1770
         Width           =   1365
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "Service Company"
         Height          =   255
         Left            =   750
         TabIndex        =   42
         Top             =   1050
         Width           =   1365
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "Date"
         Height          =   255
         Left            =   750
         TabIndex        =   41
         Top             =   330
         Width           =   1365
      End
      Begin VB.Label lbHoleSize 
         Alignment       =   1  'Right Justify
         Caption         =   "Hole Size "
         Height          =   255
         Left            =   420
         TabIndex        =   29
         Top             =   1410
         Width           =   1695
      End
   End
End
Attribute VB_Name = "frmCoreAddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 6
Option Explicit

Public Retval As Integer
'Const sDATEFORMAT = "dd/mm/yyyy"
Public dDate As Date
Public lCoreNumber As Long
Public sServiceCompany As Variant
Public sContractorService As Variant
Public sFTAuto As String
Private mvarUserSetID As Long
Public fHoleSize As Double
Public fOuterBArrelLength As Double
Public sInnerBarrelType As String
Public sBitType As String
Public sMudType As String
Public fMudWeight As Double
Public sMudWeight As String
Public fStartDepth As Double
Public sStartDepth As String
Public fEndDepth As Double
Public sEndDepth As String
Public fROPMin As Double
Public fROPMax As Double
Public fROPAvg As Double
Public fRecoveryLength As Double
Public fCoreDiameter As Double
Public sComments As String
Public bKeepopenFormation As Boolean
Public bKeepOpenService As Boolean

Private rsUserSet As ADODB.Recordset

Dim xServ As XArrayDB
Public Property Let UserSetID(vData As Long)
    mvarUserSetID = vData
End Property
Public Property Get UserSetID() As Long
     UserSetID = mvarUserSetID
End Property

Public Sub InitialiseAdd()
    Dim i As Integer, sSql As String
    
    ' We're adding a new Core Run
    Retval = ok
    btnOK.Caption = "&Add"
    btnCancel.Visible = True
    
    frmCoreAddEdit.Caption = "Add New Core Run"

    ' Display the initial information on the form
    txtCoreNumber.Text = ""
    dDate = Now
    dtpDate = dDate
   'mtxtDate.Text = "__/__/____"
   'txtServiceCompany.Text = ""
    txtHoleSize.Text = ""
    txtOuterBarrelLength.Text = ""
    txtInnerBarrelType.Text = ""
    txtMudType.Text = ""
    txtMudWeight.Text = ""
    txtStartDepth.Text = ""
    txtEndDepth.Text = ""
    txtROPMin.Text = ""
    txtROPMax.Text = ""
    txtROPAvg.Text = ""
    txtBitType.Text = ""
    txtRecoveryLength.Text = ""
    txtCoreDiameter.Text = ""
    txtComments.Text = ""
    txtFormation.Text = ""
    
   Call GetBitRunDepthDetails("")
    
    ControlsChanged Me, True
    'xCentre Me

End Sub


Private Sub GetBitRunDepthDetails(ByVal sBitRunID As String)
Dim ors As ADODB.Recordset
Dim sSql As String
Dim cu As PDSIUOM.UOM
Dim dblVar As Double

   On Error GoTo err_handler
   
   Set cu = New UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit

   sSql = "SELECT BitName,BitSize,DepthIn,DepthOut,Min_ROP,Max_ROP,Avg_ROP FROM BitRunData"
   If sBitRunID = "" Then
      sSql = sSql & " WHERE Hole_ID = " & SqlChar(Current.Well.HoleID)
      sSql = sSql & " ORDER BY DepthOut DESC,BitRunNo DESC "
   Else
      sSql = sSql & " WHERE BitRun_ID = " & SqlChar(sBitRunID)
   End If
   
   RWEB_Open
   Set ors = New ADODB.Recordset
   ors.CursorLocation = adUseClient
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   
   If ors.State = adStateOpen Then
      If Not ors.EOF Then
         
         If Not IsNull(ors.fields("BitName").Value) Then
            txtBitType.Text = ors.fields("BitName").Value
         End If
         
         If Not IsNull(ors.fields("BitSize").Value) Then
            dblVar = cu.getX("Core_Header_Table", "Hole_Size", ors.fields("BitSize").Value)
            If cu.Label("Core_Header_Table", "Hole_Size") = "mm" Then
              txtHoleSize.Text = Format$(dblVar, "0")
            Else
              txtHoleSize.Text = Format$(dblVar, "0.000")
            End If
         End If
         
         If Not IsNull(ors.fields("DepthIn").Value) Then
            dblVar = cu.getX("Core_Header_Table", "Start_Depth", ors.fields("DepthIn").Value)
            txtStartDepth.Text = Format$(dblVar, "0.00")
         End If
         If Not IsNull(ors.fields("DepthOut").Value) Then
            dblVar = cu.getX("Core_Header_Table", "End_Depth", ors.fields("DepthOut").Value)
            txtEndDepth.Text = Format$(dblVar, "0.00")
         End If
         
         If Not IsNull(ors.fields("Min_ROP").Value) Then
            dblVar = cu.getX("Core_Header_Table", "ROP_Min", ors.fields("Min_ROP").Value)
            txtROPMin.Text = Format$(dblVar, "0.00")
         End If
         If Not IsNull(ors.fields("Max_ROP").Value) Then
            dblVar = cu.getX("Core_Header_Table", "ROP_Max", ors.fields("Max_ROP").Value)
            txtROPMax.Text = Format$(dblVar, "0.00")
         End If
         If Not IsNull(ors.fields("Avg_ROP").Value) Then
            dblVar = cu.getX("Core_Header_Table", "ROP_Avg", ors.fields("Avg_ROP").Value)
            txtROPAvg.Text = Format$(dblVar, "0.00")
         End If
         
      End If
   End If
   
exit_sub:
   ReleaseObject ors
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetBitRunDepthDetails()"
   Resume exit_sub
Resume
End Sub


Private Sub btnBitInfo_Click()
Dim oBitSelect As frmBitRunSelect

   On Error GoTo err_handler
   Set oBitSelect = New frmBitRunSelect
   oBitSelect.Show vbModal, Me
   
   If oBitSelect.RetOK = True Then
      Call GetBitRunDepthDetails(oBitSelect.BitRunID)
   End If
   
exit_sub:
   ReleaseObject oBitSelect
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnBitInfo_Click()"
   Resume exit_sub
End Sub

Private Sub btnCancel_Click()
    Retval = Cancel
    Unload Me
End Sub



Private Sub btnOK_Click()

Dim sError As String

    
    ' Validate this information
    sError = ValidateCoreData()
    
    If Len(sError) = 0 Then
        ' No validation errors
        ' Tell the calling function everything is hunky dory
        Retval = ok
        dDate = dtpDate.Value
        lCoreNumber = txtCoreNumber.Text
      ' sFormation = cmbFormations.Text
      ' sServiceCompany = Trim(txtServiceCompany.Text)
        fHoleSize = val(txtHoleSize.Text)
        fCoreDiameter = val(txtCoreDiameter.Text)
        fOuterBArrelLength = val(txtOuterBarrelLength.Text)
        sInnerBarrelType = Trim$(txtInnerBarrelType.Text)
        sMudType = Trim$(txtMudType.Text)
        sBitType = Left$(Trim$(txtBitType.Text), 15)
        fMudWeight = val(txtMudWeight.Text)
        fStartDepth = val(txtStartDepth.Text)
        fEndDepth = val(txtEndDepth.Text)
        fROPMin = val(txtROPMin.Text)
        fROPMax = val(txtROPMax.Text)
        fROPAvg = val(txtROPAvg.Text)
        fRecoveryLength = val(txtRecoveryLength.Text)
        sComments = Trim$(txtComments.Text)
        'If cboContractorName.ListIndex >= 0 Then
        '  sServiceCompany = cboContractorName.Column(0)
        '  sContractorService = cboContractorName.Column(1)
        'End If

      ' Unload the form
        'Unload Me
        Hide
    Else
        MsgBox (VERRORMSG & sError)
    End If

End Sub



Private Sub cmdShowFormation_Click()
  dbService.Visible = False
  If tdbgFormation.Visible Then
    tdbgFormation.Visible = False
  Else
    tdbgFormation.Visible = True
    tdbgFormation.SetFocus
  End If
End Sub




Private Sub cmdShowService_Click()
    tdbgFormation.Visible = False
    If dbService.Visible Then
      dbService.Visible = False
     Else
      dbService.Visible = True
      dbService.ZOrder
      dbService.SetFocus
    End If
    
End Sub


Private Sub dbService_Change()
  txtService.DataChanged = True
End Sub



Private Sub dbService_LostFocus()
'    dbService.Visible = False
End Sub


Private Sub dbService_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If (Not bWriteOK) Or (Not modMain.blnWriteCoring) Then Exit Sub
    
    txtService.Text = Trim(dbService.Columns(2))
    sServiceCompany = dbService.Columns(0)
    
    If Not bKeepOpenService Then
      txtService.SetFocus
      txtService_Click
    Else
      bKeepOpenService = False
    End If
    
   
End Sub





Private Sub dtpDate_Change()
  dtpDate.DataChanged = True
End Sub

Private Sub dtpDate_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Form_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Form_Load()

Dim i As Long
Dim lBackColour As Long, bLocked As Boolean
Dim rsServ As ADODB.Recordset
Dim sSql As String

    On Error GoTo err_handler
  
   FontFormControls Me
   
    dtpDate.CustomFormat = "dd-MMM-yyyy"
    dtpDate.Format = dtpCustom
    
    bKeepopenFormation = True
    bKeepOpenService = True
 
    'Initialise the Formations Combo
    tdbgFormation.Array = frmCoreHeader.Xformation
    tdbgFormation.Refresh
    tdbgFormation.RecordSelectors = False
    
    'Build up user recordset to find currently selected user set based on ftauto
    'INNER JOIN LU_UserSet U ON T.UserSetID = U.UserSetID "
    sSql = "SELECT T.FTAuto, T.UserSetId " & _
           " FROM Well_Formation_Tops_Table T "
    Set rsUserSet = New ADODB.Recordset
    rsUserSet.CursorLocation = adUseClient
    RWEB_Open
    rsUserSet.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsUserSet.ActiveConnection = Nothing
    RWEB_Close
  
    'locate current formation
    If frmCoreHeader.Xformation.UpperBound(1) > 1 And Len(sFTAuto) > 0 Then
        i = frmCoreHeader.Xformation.Find(1, 0, sFTAuto)
        If i > 0 Then
            txtFormation = frmCoreHeader.Xformation(i, 1)
            tdbgFormation.Bookmark = i
        End If
    End If
 
  
    sSql = "SELECT mc.ContractorName,ct.ContractorType,ctl.ContractorTypeLinkID " _
        & " FROM (LU_MasterContractors mc " _
        & "     INNER JOIN LU_ContractorTypeLink ctl ON mc.ContractorID = ctl.ContractorID) " _
        & "     INNER JOIN LU_ContractorTypes ct ON ctl.ContractorTypeID = ct.ContractorTypeID " _
        & " ORDER BY ct.ContractorType, mc.ContractorName "

    Set rsServ = New ADODB.Recordset
    rsServ.CursorLocation = adUseClient
    RWEB_Open
    rsServ.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsServ.ActiveConnection = Nothing
    RWEB_Close
    
    Set xServ = New XArrayDB
    xServ.ReDim 0, 0, 0, 2
    
    Set dbService.Array = xServ
    
    If rsServ.State <> adStateClosed Then
        rsServ.MoveFirst
        i = 0
        Do While Not rsServ.EOF
            xServ(i, 0) = rsServ.fields("ContractorTypeLinkID").Value
            xServ(i, 1) = rsServ.fields("ContractorType").Value
            xServ(i, 2) = rsServ.fields("ContractorName").Value
            
            rsServ.MoveNext
            If Not rsServ.EOF Then
                i = i + 1
                xServ.AppendRows 1
            End If
        Loop
    End If
    
    dbService.RecordSelectors = False
    dbService.ReBind
    
    If rsServ.State <> adStateClosed Then
        rsServ.Close
    End If
    
    'SetContractorCbo cboContractorName
     
     
  ' Set security
    lBackColour = IIf(bWriteOK And modMain.blnWriteCoring, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
    bLocked = IIf(bWriteOK And modMain.blnWriteCoring, False, True)
    
    btnOK.Enabled = bWriteOK And modMain.blnWriteCoring
    btnBitInfo.Enabled = bWriteOK And modMain.blnWriteCoring
    
  
  ' Set up the edit screen
    Caption = "Edit Core Data  -  " & "Core # " & lCoreNumber 'rs_CoreHeader.Fields("Core_Number").Value
    btnOK.Caption = "&OK"
    'btnOK.left = (frmSWCShotsAE.width - btnOK.width) / 2
  
    
    ' ## Set form security
    ' ## Lock down the controls if read only
    If (Not bWriteOK) Or (Not modMain.blnWriteCoring) Then modMain.LockFormControls Me, "CORING"
  
    btnCancel.Enabled = True
    btnCancel.Visible = True
    btnBitInfo.Enabled = True    'Enable for View access
 
  'xCentre Me
  
      
exit_sub:
   If Not (rsServ Is Nothing) Then
      Set rsServ = Nothing
   End If
   RWEB_Close
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
   Resume Next 'exit_sub
    
End Sub





Public Sub InitialiseEdit()
Dim lBackColour As Long
Dim bLocked As Boolean
Dim i As Long
Dim stbl As String
Dim cu As UOM
Dim FoundFormAndUserSet As Boolean
    
    On Error GoTo err_handler
    
    Set cu = frmCoreHeader.cu
    
    
  ' Set security
    lBackColour = IIf(bWriteOK And modMain.blnWriteCoring, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
    bLocked = IIf(bWriteOK And modMain.blnWriteCoring, False, True)
    
    btnOK.Enabled = bWriteOK And modMain.blnWriteCoring
    'btnBitInfo.Enabled = bWriteOK And modMain.blnWriteCoring
    
  ' Set up the edit screen
   If bWriteOK And modMain.blnWriteCoring Then
      Caption = "Edit"
   Else
      Caption = "View"
   End If
   Caption = Caption & " Core Data  -  " & "Core # " & lCoreNumber 'rs_CoreHeader.Fields("Core_Number").Value
    
    btnOK.Caption = "&OK"
    'btnOK.left = (frmSWCShotsAE.width - btnOK.width) / 2
  
    dtpDate.Value = dDate
    
    txtCoreNumber.Text = lCoreNumber
'   txtServiceCompany.Text = sServiceCompany
    stbl = "Core_Header_Table"
    
    If cu.Label(stbl, "Hole_Size") = "mm" Then
      txtHoleSize.Text = Format(fHoleSize, "0")
    Else
      txtHoleSize.Text = Format(fHoleSize, "0.000")
    End If
      
    txtBitType.Text = sBitType
    txtOuterBarrelLength.Text = Format(fOuterBArrelLength, "0.00")
    txtInnerBarrelType.Text = sInnerBarrelType
     
    If cu.Label(stbl, "Core_Diameter") = "mm" Then
      txtCoreDiameter.Text = Format(fCoreDiameter, "0")
    Else
      txtCoreDiameter.Text = Format(fCoreDiameter, "0.000")
    End If
        
    txtMudType.Text = sMudType
    txtMudWeight.Text = Format(fMudWeight, "0.00")
    txtStartDepth.Text = Format(fStartDepth, "0.00")
    txtEndDepth.Text = Format(fEndDepth, "0.00")
    txtROPMin.Text = Format(fROPMin, "0.00")
    txtROPMax.Text = Format(fROPMax, "0.00")
    txtROPAvg.Text = Format(fROPAvg, "0.00")
    txtRecoveryLength.Text = Format(fRecoveryLength, "0.00")
    txtComments.Text = sComments
      
    'Locate current formation
    If Len(sFTAuto) > 0 Then
        rsUserSet.Find "FTAuto = " & SqlChar(sFTAuto)
        If Not rsUserSet.EOF Then
            mvarUserSetID = rsUserSet.fields("UserSetId").Value
        End If
    End If
    
    FoundFormAndUserSet = False
    If frmCoreHeader.Xformation.UpperBound(1) > 1 And Len(sFTAuto) > 0 Then
        i = frmCoreHeader.Xformation.Find(1, 0, sFTAuto)
        If i > 0 Then
            Do
                If frmCoreHeader.Xformation(i, 7) = mvarUserSetID Then
                    FoundFormAndUserSet = True
                    tdbgFormation.Bookmark = i
                End If
            Loop While (Not FoundFormAndUserSet And i >= 0)
        End If
    End If
    
    If FoundFormAndUserSet Then
        txtFormation.Text = frmCoreHeader.Xformation(i, 1)
    Else
        txtFormation.Text = "<None>"
    End If
    
'   locate current Service Company
    If sServiceCompany <> "" Then
        i = xServ.Find(0, 0, sServiceCompany)
        If i >= 0 Then
            txtService.Text = xServ(i, 2)
            dbService.Bookmark = i
        End If
    End If
    
    'If Not IsNull(sServiceCompany) And cboContractorName.ListCount > 0 Then
    '  For i = 0 To cboContractorName.ListCount - 1
    '     If cboContractorName.Column(0, i) = sServiceCompany And _
    '       cboContractorName.Column(1, i) = sContractorService _
    '     Then
    '       cboContractorName.ListIndex = i
    '       Exit For
    '     End If
    '  Next
    'End If
    
    btnCancel.Visible = True
    ControlsChanged Me, False
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".InitialiseEdit"
  Resume Next 'exit_sub
Resume
End Sub


Private Function ValidateCoreData()
    
Dim sCoreBM As String
Dim sSql As String
    
    On Error Resume Next
 '  Dim rsDunny As DAO.Recordset
       
    ValidateCoreData = ""
        
        ' Mandatory fields
    If Not (Len(txtCoreNumber.Text) > 0) Then
        ValidateCoreData = "Core_Number" & VMANDATORY
        Call MoveToTextBox(txtCoreNumber)
    End If
   
    If Not (Len(txtService.Text) > 0) Then
        ValidateCoreData = "Service Company" & VMANDATORY
        Call MoveToTextBox(txtService)
    End If
   
   ' If Not (Len(txtFormation.Text) > 0) Then
   '     ValidateCoreData = "Formation" & VMANDATORY
   '     Call MoveToTextBox(txtFormation)
   ' End If
   ' ElseIf Not (IsDate(mtxtDate.Text)) Then
   '     ValidateCoreData = "Date " & VMANDATORY
   '     Call MoveToTextBox(mtxtDate)
   ' End If
       
    'Check Double Fields
    If Not (IsValidDouble(txtCoreNumber)) Then
        ValidateCoreData = "Core_Number " & VNOTDOUBLE
        Call MoveToTextBox(txtCoreNumber)
    ElseIf Not (IsValidDouble(txtHoleSize.Text)) Then
        ValidateCoreData = "HoleSize " & VNOTDOUBLE
        Call MoveToTextBox(txtHoleSize)
    ElseIf Not (IsValidDouble(txtOuterBarrelLength.Text)) Then
        ValidateCoreData = "Barrel Length" & VNOTDOUBLE
        Call MoveToTextBox(txtOuterBarrelLength)
    ElseIf Not (IsValidDouble(txtCoreDiameter.Text)) Then
        ValidateCoreData = "Core Diameter" & VNOTDOUBLE
        Call MoveToTextBox(txtCoreDiameter)
    ElseIf Not (IsValidDouble(txtMudWeight.Text)) Then
        ValidateCoreData = "Mud_Weight " & VNOTDOUBLE
        Call MoveToTextBox(txtMudWeight)
    ElseIf Not (IsValidDouble(txtStartDepth.Text)) Then
        ValidateCoreData = "Start_Depth " & VNOTDOUBLE
        Call MoveToTextBox(txtStartDepth)
    ElseIf Not (IsValidDouble(txtEndDepth.Text)) Then
        ValidateCoreData = "End_Depth " & VNOTDOUBLE
        Call MoveToTextBox(txtEndDepth)
    ElseIf Not (IsValidDouble(txtROPMin.Text)) Then
        ValidateCoreData = "ROP_Min " & VNOTDOUBLE
        Call MoveToTextBox(txtROPMin)
    ElseIf Not (IsValidDouble(txtROPMax.Text)) Then
        ValidateCoreData = "ROP_Max " & VNOTDOUBLE
        Call MoveToTextBox(txtROPMax)
    ElseIf Not (IsValidDouble(txtROPAvg.Text)) Then
        ValidateCoreData = "ROP_Avg " & VNOTDOUBLE
        Call MoveToTextBox(txtROPAvg)
    ElseIf Not (IsValidDouble(txtRecoveryLength.Text)) Then
        ValidateCoreData = "Recovery_Length " & VNOTDOUBLE
        Call MoveToTextBox(txtRecoveryLength)
    End If

    'Validate Long Integer Fields
    If Not (IsValidLong(txtCoreNumber.Text)) Then
        ValidateCoreData = "Core_Number " & VNOTLONG
        Call MoveToTextBox(txtCoreNumber)
    End If
    

End Function

Private Sub dtpDate_KeyPress(KeyAscii As Integer)
  
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case 27
      dtpDate.Value = dDate
    Case Else
      '
  End Select
    
End Sub



Private Sub Frame1_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Frame2_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Frame3_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Frame4_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Frame5_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Label1_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Label10_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Label2_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Label4_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Label6_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Label8_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub Label9_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub lbHoleSize_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub lblCoreDiameter_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub lblEndDepth_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub lblFormation_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub lblMudWeight_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub lblOuterBarrelLength_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub lblRecLength_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub lblROPAvg_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub lblROPMax_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub lblROPMin_Click()
  dbService.Visible = False
End Sub

Private Sub lblStartDepth_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub



Private Sub tdbgFormation_LostFocus()
'  tdbgFormation.Visible = False
End Sub


Private Sub tdbgFormation_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
   
   If (Not bWriteOK) Or (Not modMain.blnWriteCoring) Then Exit Sub
   
   txtFormation = Trim(tdbgFormation.Columns(1))
   sFTAuto = tdbgFormation.Columns(0)
   If Len(tdbgFormation.Columns(7)) = 0 Then
        mvarUserSetID = 0
   Else
        mvarUserSetID = CLng(tdbgFormation.Columns(7))
   End If
   If Not bKeepopenFormation Then
     txtFormation.SetFocus
     txtFormation_Click
   Else
     bKeepopenFormation = False
   End If
   
End Sub


Private Sub tdbgFormation_SelChange(Cancel As Integer)
  tdbgFormation.SetFocus
End Sub


Private Sub txtBitType_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtBitType_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub



Private Sub txtComments_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtCoreDiameter_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtCoreDiameter_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub


Private Sub txtCoreNumber_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtCoreNumber_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub



Private Sub txtEndDepth_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtEndDepth_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub

Private Sub txtFormation_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtFormation_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub

Private Sub txtHoleSize_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtHoleSize_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub


Private Sub txtInnerBarrelType_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtMudType_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtMudType_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub



Private Sub txtMudWeight_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtMudWeight_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub

Private Sub txtOuterBarrelLength_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtOuterBarrelLength_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub



Private Sub txtRecoveryLength_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtRecoveryLength_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub



Private Sub txtROPAvg_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtROPAvg_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub


Private Sub txtROPMax_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtROPMax_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub


Private Sub txtROPMin_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtROPMin_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub


Private Sub txtServiceCompany_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub


Private Sub txtService_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtStartDepth_Click()
  dbService.Visible = False
  tdbgFormation.Visible = False
End Sub

Private Sub txtStartDepth_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case vbKeyReturn
      SendKeys "{TAB}"
    Case vbKeyEscape
      '
    Case Else
      '
  End Select
End Sub
