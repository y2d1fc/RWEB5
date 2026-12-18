VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmMergeTops 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Merge Formation Tops"
   ClientHeight    =   8355
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9765
   ControlBox      =   0   'False
   HelpContextID   =   45
   Icon            =   "frmMergeTops.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   8355
   ScaleWidth      =   9765
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   345
      Left            =   8400
      TabIndex        =   9
      Top             =   7920
      Width           =   1260
   End
   Begin VB.CommandButton cmdCopyAll 
      Caption         =   "Copy &All"
      Enabled         =   0   'False
      Height          =   345
      Left            =   6960
      TabIndex        =   7
      Top             =   7920
      Width           =   1260
   End
   Begin VB.ComboBox cboUserSet 
      Height          =   315
      Index           =   1
      Left            =   2490
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   4080
      Width           =   2145
   End
   Begin VB.ComboBox cboUserSet 
      Height          =   315
      Index           =   0
      Left            =   2580
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   150
      Width           =   2145
   End
   Begin TrueDBGrid80.TDBGrid dbgFormation 
      DragIcon        =   "frmMergeTops.frx":000C
      Height          =   3375
      Index           =   0
      Left            =   30
      TabIndex        =   5
      Top             =   540
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   5953
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Basin"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Formation Name"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Predicted   Depth    (x MDRT)"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Predicted     Depth    (x TVDRT)"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "  Actual        Depth      (x MDRT)"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "   Actual        Depth    (x TVDRT)"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Picks Based On"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Comments"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   8
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).AllowSizing=   -1  'True
      Splits(0).RecordSelectorWidth=   503
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=8"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2699"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2619"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=512"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=0"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(13)=   "Column(2).Width=1535"
      Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1455"
      Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=514"
      Splits(0)._ColumnProps(18)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(19)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(20)=   "Column(3).Width=1588"
      Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=1508"
      Splits(0)._ColumnProps(23)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._ColStyle=514"
      Splits(0)._ColumnProps(25)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(26)=   "Column(4).Width=1508"
      Splits(0)._ColumnProps(27)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(4)._WidthInPix=1429"
      Splits(0)._ColumnProps(29)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(30)=   "Column(4)._ColStyle=514"
      Splits(0)._ColumnProps(31)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(32)=   "Column(5).Width=1535"
      Splits(0)._ColumnProps(33)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(34)=   "Column(5)._WidthInPix=1455"
      Splits(0)._ColumnProps(35)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(36)=   "Column(5)._ColStyle=514"
      Splits(0)._ColumnProps(37)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(38)=   "Column(6).Width=1482"
      Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=1402"
      Splits(0)._ColumnProps(41)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(42)=   "Column(6)._ColStyle=513"
      Splits(0)._ColumnProps(43)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(44)=   "Column(7).Width=4974"
      Splits(0)._ColumnProps(45)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(7)._WidthInPix=4895"
      Splits(0)._ColumnProps(47)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(7)._ColStyle=512"
      Splits(0)._ColumnProps(49)=   "Column(7).Order=8"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowAddNew     =   -1  'True
      AllowUpdate     =   0   'False
      DataMode        =   2
      DefColWidth     =   0
      HeadLines       =   3
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      OLEDropMode     =   1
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=69,.parent=2,.namedParent=71"
      _StyleDefs(19)  =   "FilterBarStyle:id=72,.parent=1,.namedParent=74"
      _StyleDefs(20)  =   "Splits(0).Style:id=11,.parent=1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=20,.parent=4,.alignment=2"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=13,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=15,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8,.namedParent=34"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=70,.parent=69"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=73,.parent=72"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=24,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12,.alignment=2"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13,.alignment=3"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=64,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=61,.parent=12,.alignment=3"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=62,.parent=13,.alignment=3"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=63,.parent=15"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=28,.parent=11,.alignment=1,.wraptext=-1,.locked=0"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=12,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=13,.alignment=3"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=15"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=40,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=37,.parent=12,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=38,.parent=13,.alignment=3"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=39,.parent=15"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=44,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=41,.parent=12,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=42,.parent=13,.alignment=3"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=43,.parent=15"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=48,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=45,.parent=12,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=46,.parent=13,.alignment=3"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=47,.parent=15"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=52,.parent=11,.alignment=2,.locked=0"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=49,.parent=12,.alignment=2"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=50,.parent=13,.alignment=3"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=51,.parent=15"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=56,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=53,.parent=12,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=54,.parent=13,.alignment=3"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=55,.parent=15"
      _StyleDefs(64)  =   "Named:id=29:Normal"
      _StyleDefs(65)  =   ":id=29,.parent=0"
      _StyleDefs(66)  =   "Named:id=30:Heading"
      _StyleDefs(67)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(68)  =   ":id=30,.wraptext=-1"
      _StyleDefs(69)  =   "Named:id=31:Footing"
      _StyleDefs(70)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(71)  =   "Named:id=32:Selected"
      _StyleDefs(72)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(73)  =   "Named:id=33:Caption"
      _StyleDefs(74)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(75)  =   "Named:id=34:HighlightRow"
      _StyleDefs(76)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(77)  =   "Named:id=35:EvenRow"
      _StyleDefs(78)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(79)  =   "Named:id=36:OddRow"
      _StyleDefs(80)  =   ":id=36,.parent=29"
      _StyleDefs(81)  =   "Named:id=71:RecordSelector"
      _StyleDefs(82)  =   ":id=71,.parent=30"
      _StyleDefs(83)  =   "Named:id=74:FilterBar"
      _StyleDefs(84)  =   ":id=74,.parent=29"
   End
   Begin TrueDBGrid80.TDBGrid dbgFormation 
      DragIcon        =   "frmMergeTops.frx":044E
      Height          =   3375
      Index           =   1
      Left            =   0
      TabIndex        =   6
      Top             =   4470
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   5953
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Basin"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Formation Name"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Predicted   Depth    (x MDRT)"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Predicted     Depth    (x TVDRT)"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "  Actual        Depth      (x MDRT)"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "   Actual        Depth    (x TVDRT)"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Picks Based On"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Comments"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   8
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).AllowSizing=   -1  'True
      Splits(0).RecordSelectorWidth=   503
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=8"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2699"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2619"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=512"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=0"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(13)=   "Column(2).Width=1535"
      Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1455"
      Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=514"
      Splits(0)._ColumnProps(18)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(19)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(20)=   "Column(3).Width=1588"
      Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=1508"
      Splits(0)._ColumnProps(23)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._ColStyle=514"
      Splits(0)._ColumnProps(25)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(26)=   "Column(4).Width=1508"
      Splits(0)._ColumnProps(27)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(4)._WidthInPix=1429"
      Splits(0)._ColumnProps(29)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(30)=   "Column(4)._ColStyle=514"
      Splits(0)._ColumnProps(31)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(32)=   "Column(5).Width=1535"
      Splits(0)._ColumnProps(33)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(34)=   "Column(5)._WidthInPix=1455"
      Splits(0)._ColumnProps(35)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(36)=   "Column(5)._ColStyle=514"
      Splits(0)._ColumnProps(37)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(38)=   "Column(6).Width=1482"
      Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=1402"
      Splits(0)._ColumnProps(41)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(42)=   "Column(6)._ColStyle=513"
      Splits(0)._ColumnProps(43)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(44)=   "Column(7).Width=4974"
      Splits(0)._ColumnProps(45)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(7)._WidthInPix=4895"
      Splits(0)._ColumnProps(47)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(7)._ColStyle=512"
      Splits(0)._ColumnProps(49)=   "Column(7).Order=8"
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
      HeadLines       =   3
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      OLEDropMode     =   1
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=69,.parent=2,.namedParent=71"
      _StyleDefs(19)  =   "FilterBarStyle:id=72,.parent=1,.namedParent=74"
      _StyleDefs(20)  =   "Splits(0).Style:id=11,.parent=1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=20,.parent=4,.alignment=2"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=13,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=15,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8,.namedParent=34"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=70,.parent=69"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=73,.parent=72"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=24,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12,.alignment=2"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13,.alignment=3"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=64,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=61,.parent=12,.alignment=3"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=62,.parent=13,.alignment=3"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=63,.parent=15"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=28,.parent=11,.alignment=1,.wraptext=-1,.locked=0"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=12,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=13,.alignment=3"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=15"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=40,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=37,.parent=12,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=38,.parent=13,.alignment=3"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=39,.parent=15"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=44,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=41,.parent=12,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=42,.parent=13,.alignment=3"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=43,.parent=15"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=48,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=45,.parent=12,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=46,.parent=13,.alignment=3"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=47,.parent=15"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=52,.parent=11,.alignment=2,.locked=0"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=49,.parent=12,.alignment=2"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=50,.parent=13,.alignment=3"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=51,.parent=15"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=56,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=53,.parent=12,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=54,.parent=13,.alignment=3"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=55,.parent=15"
      _StyleDefs(64)  =   "Named:id=29:Normal"
      _StyleDefs(65)  =   ":id=29,.parent=0"
      _StyleDefs(66)  =   "Named:id=30:Heading"
      _StyleDefs(67)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(68)  =   ":id=30,.wraptext=-1"
      _StyleDefs(69)  =   "Named:id=31:Footing"
      _StyleDefs(70)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(71)  =   "Named:id=32:Selected"
      _StyleDefs(72)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(73)  =   "Named:id=33:Caption"
      _StyleDefs(74)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(75)  =   "Named:id=34:HighlightRow"
      _StyleDefs(76)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(77)  =   "Named:id=35:EvenRow"
      _StyleDefs(78)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(79)  =   "Named:id=36:OddRow"
      _StyleDefs(80)  =   ":id=36,.parent=29"
      _StyleDefs(81)  =   "Named:id=71:RecordSelector"
      _StyleDefs(82)  =   ":id=71,.parent=30"
      _StyleDefs(83)  =   "Named:id=74:FilterBar"
      _StyleDefs(84)  =   ":id=74,.parent=29"
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Caption         =   "OR"
      Height          =   195
      Left            =   6382
      TabIndex        =   8
      Top             =   210
      Visible         =   0   'False
      Width           =   405
   End
   Begin VB.Label Label2 
      Caption         =   "drag and drop the records you want to copy onto the Destination Grid"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   6900
      TabIndex        =   2
      Top             =   90
      Visible         =   0   'False
      Width           =   2715
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Destination"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   90
      TabIndex        =   1
      Top             =   4110
      Width           =   2145
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      Caption         =   "Copy From"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   0
      TabIndex        =   0
      Top             =   180
      Width           =   2265
   End
End
Attribute VB_Name = "frmMergeTops"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 45
Option Explicit

Private rs_Formation(0 To 1) As ADODB.Recordset
Private rs_clone(0 To 1) As ADODB.Recordset
Private rs_Tops  As ADODB.Recordset
Private rs_Basin As ADODB.Recordset

Private nUserSet As Long
Private inumrecs(0 To 1) As Integer
Private DataChanged As Boolean
Public cu As UOM
Dim dragFromBM As Variant
Dim overCol(0 To 1) As Integer
Dim overRow(0 To 1) As Long
Dim igrid As Integer
Dim gridmaxrow(0 To 1) As Long


Private Sub cboUserSet_Click(index As Integer)
  
  
  On Error GoTo err_handler
  
  If Not Me.Visible Then Exit Sub
  If cboUserSet(index).ListIndex < 0 Then Exit Sub
 
  Screen.MousePointer = vbHourglass
  On Error Resume Next
  rs_Formation(index).Close
  
  igrid = index
  nUserSet = cboUserSet(index).ItemData(cboUserSet(index).ListIndex)
  
  'ReLoad
  Call refreshSeq
  
  cmdCopyAll.Enabled = rs_Formation(0).RecordCount > 0 _
    And cboUserSet(1).ListIndex >= 0
    
  Screen.MousePointer = vbNormal
  
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cboUserSet_Click"
  Resume Next 'exit_sub
  
End Sub



Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub cmdCopyAll_Click()

Dim i As Integer, k As Long
Dim NextKey As String
Dim NextSeq As Long
Dim bCheckDuplicates As Boolean
Dim DataChanged As Boolean
Dim OkToAdd As Boolean

  On Error GoTo err_handler

  rs_Formation(0).MoveFirst
  
  If rs_Formation(1).RecordCount > 0 Then
    bCheckDuplicates = True
    rs_Formation(1).MoveLast
    NextSeq = rs_Formation(1).fields("Seq").value + 1
    rs_Formation(1).MoveFirst
  Else
    NextSeq = 1
    bCheckDuplicates = False
  End If
  
  
  DataChanged = False

 
  Do While Not rs_Formation(0).EOF
    
    OkToAdd = True
    
    If bCheckDuplicates Then
      rs_Formation(1).Filter = "[FormationId]=" _
        & rs_Formation(0).fields("FormationId") _
        & " AND [BasinID]=" & rs_Formation(0).fields("BasinID")
      
      If rs_Formation(1).RecordCount > 0 Then
      
'       is this ok to overwrite?  highlight the record and popup a message
        dbgFormation(0).Bookmark = MakeBookmark(rs_Formation(0).AbsolutePosition)
        DoEvents
        If MsgBox("Formation already exists in destination.  OK to overwrite?", _
          vbYesNo) = vbYes Then
          
        ' this record can be replaced.  overwrite all fields other than
        ' primary key and data set key
          For i = 0 To rs_Formation(1).fields.Count - 1
            If rs_Formation(1).fields(i).Name <> "FTAuto" And _
              rs_Formation(1).fields(i).Name <> "UserSetID" _
            Then
              rs_Formation(1).fields(i).value = rs_Formation(0).fields(i).value
            End If
          Next
          
          rs_Formation(1).Update
          DataChanged = True
              
        End If
        
        OkToAdd = False
    
      End If
      
      rs_Formation(1).Filter = ""
      
    End If
    
    If OkToAdd Then

'     adding a new record.  need to create a primary key
      NextKey = CreateGUID
         
      rs_Formation(1).AddNew
      For i = 1 To rs_Formation(1).fields.Count - 1
        If rs_Formation(1).fields(i).Name = "FTAuto" Then
          rs_Formation(1).fields(i).value = NextKey
        ElseIf rs_Formation(1).fields(i).Name = "UserSetID" Then
          rs_Formation(1).fields(i).value = nUserSet
        ElseIf rs_Formation(1).fields(i).Name = "Seq" Then
          rs_Formation(1).fields(i).value = NextSeq
        Else
          rs_Formation(1).fields(i).value = rs_Formation(0).fields(i).value
        End If
        
        Debug.Print rs_Formation(1).fields(i).Name _
            & ", " & rs_Formation(1).fields(i).value
        
      Next
       
      rs_Formation(1).Update
      DataChanged = True
      NextSeq = NextSeq + 1
      
    End If
    
    rs_Formation(0).MoveNext
     
  Loop
    
  'Call refreshSeq
    
  If Not DataChanged Then Exit Sub
  
  RWEB_Open
  Set rs_Formation(1).ActiveConnection = cnRweb
  rs_Formation(1).UpdateBatch
  rs_Formation(1).Close
  rs_Formation(1).open
  Set rs_Formation(1).ActiveConnection = Nothing
   RWEB_Close
  
 gridmaxrow(1) = rs_Formation(1).RecordCount
 igrid = 1
 dbgFormation(1).ReBind
 If rs_Formation(1).RecordCount > 0 Then
   dbgFormation(1).Bookmark = MakeBookmark(1)
 Else
   dbgFormation(1).Bookmark = Null
 End If
 
  
 cmdCopyAll.Enabled = False  'we can't copy successive datasets yet.
 
  
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdCopyAll_Click"
  Resume exit_sub
  
    
End Sub


Private Sub refreshSeq()
   Dim NextSeq As Integer
   Dim j As Integer
   NextSeq = 1
   ReLoad
   If rs_Formation(igrid).RecordCount > 0 Then
      rs_Formation(igrid).MoveFirst
      For j = 0 To rs_Formation(igrid).RecordCount - 1
         rs_Formation(igrid).fields("Seq").value = NextSeq
         rs_Formation(igrid).Update
         NextSeq = NextSeq + 1
         rs_Formation(igrid).MoveNext
      Next
      
      RWEB_Open
      Set rs_Formation(igrid).ActiveConnection = cnRweb
      rs_Formation(igrid).UpdateBatch
      rs_Formation(igrid).Close
      rs_Formation(igrid).open
      Set rs_Formation(igrid).ActiveConnection = Nothing
      RWEB_Close
   End If
   
   
End Sub



Private Sub dbgFormation_UnboundReadDataEx(index As Integer, ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer, j As Integer
    Dim RowsFetched As Integer, i As Long
    Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler

    RowsFetched = 0
    
    For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        MaxRow = gridmaxrow(index)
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
    dbgFormation(index).ApproxCount = MaxRow
    
exit_sub:
  Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgFormation_UnboundReadDataEx"
    Resume exit_sub
      
End Sub

Private Sub Form_Load()
  
  Dim i As Long, N As Long
  Dim X As Variant
  Dim sCap As String
  Dim rs As ADODB.Recordset
  Dim cItem As TrueDBGrid80.ValueItem
  Dim sSql As String
  
  FontFormControls Me
  
  Set rs_Formation(0) = New ADODB.Recordset
  Set rs_Formation(1) = New ADODB.Recordset
  
    
  Set cu = frmWellEdit.cu
  
'
' setup unit labels in grid column headings:-
'
  For i = 0 To 1
    With dbgFormation(i)
      sCap = .Columns(2).Caption
      .Columns(2).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
      & cu.Label("Well_Formation_Tops_Table", "Depth_Prognosis_MD") _
      & Mid(sCap, InStr(sCap, "(x") + 2)
  
      sCap = .Columns(3).Caption
      .Columns(3).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
      & cu.Label("Well_Formation_Tops_Table", "Depth_Prognosis_TVD") _
      & Mid(sCap, InStr(sCap, "(x") + 2)
     
      sCap = .Columns(4).Caption
      .Columns(4).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_MD") _
      & Mid(sCap, InStr(sCap, "(x") + 2)
      
      sCap = .Columns(5).Caption
      .Columns(5).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
      & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_TVD") _
      & Mid(sCap, InStr(sCap, "(x") + 2)
    End With
  Next
  
  dbgFormation(0).AllowAddNew = False
  dbgFormation(1).AllowAddNew = True
  
 
        
' Populate userset of top picks  combo:-
  Set rs = New ADODB.Recordset
  rs.CursorLocation = adUseClient
  sSql = "SELECT UserSetID, UserSetName From LU_UserSet WHERE (DataSourceID = " _
    & SqlChar(Cur_DataSource) & ") ORDER BY UserSetName"
  RWEB_Open
  rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs.ActiveConnection = Nothing
   RWEB_Close
  
  For N = 0 To 1
    cboUserSet(N).Clear
    rs.MoveFirst
    If rs.RecordCount > 0 Then
      For i = 0 To rs.RecordCount - 1
        cboUserSet(N).AddItem rs!UserSetName
        cboUserSet(N).ItemData(i) = rs!UserSetID
        If rs!UserSetID = Cur_UserSet Then cboUserSet(N).ListIndex = i
        rs.MoveNext
      Next
    End If
   Next
   
   rs.Close
   Set rs = Nothing
   
   cboUserSet(1).ListIndex = -1
   
   
   
' Populate Basin lookup recordset
  Set rs_Basin = New ADODB.Recordset
  sSql = "Select BasinId, Basin_Name from LU_Basins where DataSourceID = " _
    & SqlChar(Cur_DataSource) & " ORDER BY Basin_Name"
  RWEB_Open
  rs_Basin.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_Basin.ActiveConnection = Nothing
   RWEB_Close
  

' Populate Formation tops lookup recordset
  sSql = "SELECT Formation_Name, FormationID From LU_Formations " _
    & "WHERE DataSourceID = " & SqlChar(Cur_DataSource) & " ORDER BY Formation_Name"
  
  Set rs_Tops = New ADODB.Recordset
  RWEB_Open
  rs_Tops.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_Tops.ActiveConnection = Nothing
   RWEB_Close
   
   
     
' get data
  igrid = 0
  gridmaxrow(0) = 0
  gridmaxrow(1) = 0
  dbgFormation(0).ReBind
  dbgFormation(0).Bookmark = Null
  nUserSet = Cur_UserSet
  ReLoad
   
  
End Sub


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
   
    Dim index As Long
    Dim X As Variant
    Dim stbl As String
    Dim F As ADODB.Field
    
    On Error GoTo err_handler
    
    stbl = "Well_Formation_Tops_Table"
        
'   Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    
    If index < abs_Start Or index >= gridmaxrow(igrid) + abs_Start Or _
       Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        rs_Formation(igrid).AbsolutePosition = index
        Select Case Col
            Case 0
              rs_Basin.Filter = "[BasinID]=" & rs_Formation(igrid)!BasinId
              GetUserData = rs_Basin!Basin_Name
            Case 1
              rs_Tops.Filter = "[FormationID]=" & rs_Formation(igrid)![FormationID]
              GetUserData = rs_Tops![Formation_Name]
            Case 2
              Set F = rs_Formation(igrid)!Depth_Prognosis_MD
              X = cu.getX(stbl, F.Name, F.value)
              GetUserData = IIf(IsNull(X), X, Format(X, "#.00"))
            Case 3
              Set F = rs_Formation(igrid)!Depth_Prognosis_TVD
              X = cu.getX(stbl, F.Name, F.value)
              GetUserData = IIf(IsNull(X), X, Format(X, "#.00"))
            Case 4
              Set F = rs_Formation(igrid)!Actual_Prognosis_MD
              X = cu.getX(stbl, F.Name, F.value)
              GetUserData = IIf(IsNull(X), X, Format(X, "#.00"))
            Case 5
              Set F = rs_Formation(igrid)!Actual_Prognosis_TVD
              X = cu.getX(stbl, F.Name, F.value)
              GetUserData = IIf(IsNull(X), X, Format(X, "#.00"))
            Case 6
              GetUserData = rs_Formation(igrid)!Picks_Based_On
            Case 7
              GetUserData = rs_Formation(igrid)![Comments]
            Case Else
              'this should not have happened!
        End Select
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
   Resume Next 'exit_function
  
End Function
Private Sub ReLoad()
      
  Dim sSql As String
  Dim rs As ADODB.Recordset
  Dim cItem As TrueDBGrid80.ValueItem
  Dim i As Long, N As Long
  Dim sParentFilter As String
  Dim k As Long
  
  On Error GoTo err_handler
      
    
' open database
  sSql = "SELECT case when isnull(Depth_Prognosis_MD, '') = '' then Actual_Prognosis_MD else Depth_Prognosis_MD end as SortDepth, FTAuto, HoleId, UserSetID, Seq, BasinID, FmAge, TWT, SeismicEvent, " _
    & " FormationID, Depth_Prognosis_MD, Depth_Prognosis_TVD, " _
    & " Actual_Prognosis_MD , Actual_Prognosis_TVD, ThicknessTVT, " _
    & " ThicknessMD , Picks_Based_On, Comments From Well_Formation_Tops_Table " _
    & " WHERE HoleId = " & SqlChar(Current.Well.HoleID) _
    & " AND UserSetID = " & nUserSet
  
  
' build parent hole filter to make top-hole data visible (& read only!)

  'ARS-20120406
  Dim dblActualPrognosisMD_SI As Double

  sParentFilter = ""
  If UBound(ParentHoles, 2) > 0 Then
    For i = 1 To UBound(ParentHoles, 2)
      If Not IsNull(ParentHoles(2, i)) Then
        
        'ARS-20120406
        'when doing query from database, all numeric value must be in SI value
        dblActualPrognosisMD_SI = cu.storeY("Well_Formation_Tops_Table", "Depth_Prognosis_MD", ParentHoles(2, i))
      
        'ARS-20120406
        'filtering query using Actual_Prognosis_MD in SI dan UserSetID
        sParentFilter = sParentFilter _
          & " OR (Well_Formation_Tops_Table.HoleID = " & SqlChar(ParentHoles(1, i)) _
          & " AND Well_Formation_Tops_Table.Actual_Prognosis_MD <= " _
          & dblActualPrognosisMD_SI & " and UserSetID = " & nUserSet & ") "
      
        'original
'        sParentFilter = sParentFilter _
'          & " OR (Well_Formation_Tops_Table.HoleID = " & SqlChar(ParentHoles(1, i)) _
'          & " AND Well_Formation_Tops_Table.Actual_Prognosis_MD <= " _
'          & ParentHoles(2, i) & ") "

      End If
    Next
  End If
   
   '
  'sSql = sSql & sParentFilter & " ORDER BY Seq"
  'sSql = sSql & sParentFilter & " ORDER BY Depth_Prognosis_MD, Actual_Prognosis_MD"
  sSql = sSql & sParentFilter & " ORDER BY SortDepth"
  
  
    
  rs_Formation(igrid).CursorLocation = adUseClient
  RWEB_Open
  rs_Formation(igrid).open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_Formation(igrid).Properties("Update Criteria") = adCriteriaKey
  rs_Formation(igrid).fields("Seq").Properties("Optimize") = True            '
  
  Set rs_Formation(igrid).ActiveConnection = Nothing
   RWEB_Close
  
' Populate grid recordset clone
  Set rs_clone(igrid) = New ADODB.Recordset
  Set rs_clone(igrid) = rs_Formation(igrid).Clone


  gridmaxrow(igrid) = rs_Formation(igrid).RecordCount
  MaxCol = 8
  dbgFormation(igrid).ReBind
  If gridmaxrow(igrid) > 0 Then
    dbgFormation(igrid).Bookmark = MakeBookmark(rs_Formation(igrid).AbsolutePosition)
  Else
    dbgFormation(igrid).Bookmark = Null
  End If
  
  
      
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".ReLoad"
  Resume Next 'exit_sub
  
End Sub


Private Sub Form_Unload(Cancel As Integer)
  
  On Error Resume Next
  
  rs_Formation(0).Close
  rs_Formation(1).Close
  Set rs_Formation(0) = Nothing
  Set rs_Formation(1) = Nothing
  
End Sub

