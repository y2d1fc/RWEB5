VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmWLPressureDataViewer 
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Data Viewer"
   ClientHeight    =   7740
   ClientLeft      =   165
   ClientTop       =   405
   ClientWidth     =   8100
   HelpContextID   =   75
   Icon            =   "frmWLPressureDataViewer.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7740
   ScaleWidth      =   8100
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.ListView lvwViewer 
      Height          =   2355
      Left            =   60
      TabIndex        =   0
      Top             =   600
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   4154
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin TrueDBGrid80.TDBGrid dbgDataView 
      Height          =   5265
      Left            =   180
      TabIndex        =   1
      Top             =   150
      Width           =   5715
      _ExtentX        =   10081
      _ExtentY        =   9287
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Well"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Hole"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "SuiteID"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Suite"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "RunID"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Run"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Pretest"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Depth"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "FSIP"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Hydro"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Mobility"
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Status"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Oil"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Gas"
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Water"
      Columns(14).DataField=   ""
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Outlier"
      Columns(15).DataField=   ""
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "Sample"
      Columns(16).DataField=   ""
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "Comments"
      Columns(17).DataField=   ""
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "Annual Pressure Before"
      Columns(18).DataField=   ""
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "Annual Pressure After"
      Columns(19).DataField=   ""
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   20
      Splits(0)._UserFlags=   0
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=20"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2328"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2249"
      Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=131585"
      Splits(0)._ColumnProps(5)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=794"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=714"
      Splits(0)._ColumnProps(10)=   "Column(1)._ColStyle=131585"
      Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(12)=   "Column(2).Width=873"
      Splits(0)._ColumnProps(13)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(14)=   "Column(2)._WidthInPix=794"
      Splits(0)._ColumnProps(15)=   "Column(2)._ColStyle=131585"
      Splits(0)._ColumnProps(16)=   "Column(2).Visible=0"
      Splits(0)._ColumnProps(17)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(18)=   "Column(3).Width=873"
      Splits(0)._ColumnProps(19)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(20)=   "Column(3)._WidthInPix=794"
      Splits(0)._ColumnProps(21)=   "Column(3)._ColStyle=131585"
      Splits(0)._ColumnProps(22)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(23)=   "Column(4).Width=926"
      Splits(0)._ColumnProps(24)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(25)=   "Column(4)._WidthInPix=847"
      Splits(0)._ColumnProps(26)=   "Column(4)._ColStyle=131585"
      Splits(0)._ColumnProps(27)=   "Column(4).Visible=0"
      Splits(0)._ColumnProps(28)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(29)=   "Column(5).Width=741"
      Splits(0)._ColumnProps(30)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(5)._WidthInPix=661"
      Splits(0)._ColumnProps(32)=   "Column(5)._ColStyle=131585"
      Splits(0)._ColumnProps(33)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(34)=   "Column(6).Width=1535"
      Splits(0)._ColumnProps(35)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(36)=   "Column(6)._WidthInPix=1455"
      Splits(0)._ColumnProps(37)=   "Column(6)._ColStyle=131585"
      Splits(0)._ColumnProps(38)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(39)=   "Column(7).Width=1402"
      Splits(0)._ColumnProps(40)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(41)=   "Column(7)._WidthInPix=1323"
      Splits(0)._ColumnProps(42)=   "Column(7)._ColStyle=131585"
      Splits(0)._ColumnProps(43)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(44)=   "Column(8).Width=1323"
      Splits(0)._ColumnProps(45)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(8)._WidthInPix=1244"
      Splits(0)._ColumnProps(47)=   "Column(8)._ColStyle=131585"
      Splits(0)._ColumnProps(48)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(49)=   "Column(9).Width=1455"
      Splits(0)._ColumnProps(50)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(51)=   "Column(9)._WidthInPix=1376"
      Splits(0)._ColumnProps(52)=   "Column(9)._ColStyle=131585"
      Splits(0)._ColumnProps(53)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(54)=   "Column(10).Width=1402"
      Splits(0)._ColumnProps(55)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(56)=   "Column(10)._WidthInPix=1323"
      Splits(0)._ColumnProps(57)=   "Column(10)._ColStyle=131585"
      Splits(0)._ColumnProps(58)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(59)=   "Column(11).Width=2011"
      Splits(0)._ColumnProps(60)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(61)=   "Column(11)._WidthInPix=1931"
      Splits(0)._ColumnProps(62)=   "Column(11)._ColStyle=131585"
      Splits(0)._ColumnProps(63)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(64)=   "Column(12).Width=609"
      Splits(0)._ColumnProps(65)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(66)=   "Column(12)._WidthInPix=529"
      Splits(0)._ColumnProps(67)=   "Column(12)._ColStyle=131585"
      Splits(0)._ColumnProps(68)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(69)=   "Column(13).Width=529"
      Splits(0)._ColumnProps(70)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(71)=   "Column(13)._WidthInPix=450"
      Splits(0)._ColumnProps(72)=   "Column(13)._ColStyle=131585"
      Splits(0)._ColumnProps(73)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(74)=   "Column(14).Width=688"
      Splits(0)._ColumnProps(75)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(76)=   "Column(14)._WidthInPix=609"
      Splits(0)._ColumnProps(77)=   "Column(14)._ColStyle=131585"
      Splits(0)._ColumnProps(78)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(79)=   "Column(15).Width=556"
      Splits(0)._ColumnProps(80)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(81)=   "Column(15)._WidthInPix=476"
      Splits(0)._ColumnProps(82)=   "Column(15)._ColStyle=131585"
      Splits(0)._ColumnProps(83)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(84)=   "Column(16).Width=529"
      Splits(0)._ColumnProps(85)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(86)=   "Column(16)._WidthInPix=450"
      Splits(0)._ColumnProps(87)=   "Column(16)._ColStyle=131585"
      Splits(0)._ColumnProps(88)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(89)=   "Column(17).Width=4313"
      Splits(0)._ColumnProps(90)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(91)=   "Column(17)._WidthInPix=4233"
      Splits(0)._ColumnProps(92)=   "Column(17)._ColStyle=131584"
      Splits(0)._ColumnProps(93)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(94)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(95)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(96)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(97)=   "Column(18)._ColStyle=131585"
      Splits(0)._ColumnProps(98)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(99)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(100)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(101)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(102)=   "Column(19)._ColStyle=131585"
      Splits(0)._ColumnProps(103)=   "Column(19).Order=20"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Arial"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Arial"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      MultiSelect     =   2
      OLEDragMode     =   1
      OLEDropMode     =   2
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
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.alignment=2"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=145,.parent=2,.namedParent=147"
      _StyleDefs(19)  =   "FilterBarStyle:id=148,.parent=1,.namedParent=150"
      _StyleDefs(20)  =   "Splits(0).Style:id=11,.parent=1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=13,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=15,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=146,.parent=145"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=149,.parent=148"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=11,.wraptext=-1"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=12"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=13"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=15"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=80,.parent=11"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=77,.parent=12"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=78,.parent=13"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=79,.parent=15"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=44,.parent=11"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=41,.parent=12"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=42,.parent=13"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=43,.parent=15"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=76,.parent=11"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=73,.parent=12"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=74,.parent=13"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=75,.parent=15"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=60,.parent=11"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=57,.parent=12"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=58,.parent=13"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=59,.parent=15"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=64,.parent=11"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=61,.parent=12"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=62,.parent=13"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=63,.parent=15"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=68,.parent=11"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=65,.parent=12"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=66,.parent=13"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=67,.parent=15"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=72,.parent=11"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=69,.parent=12"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=70,.parent=13"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=71,.parent=15"
      _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=40,.parent=11"
      _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=37,.parent=12"
      _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=38,.parent=13"
      _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=39,.parent=15"
      _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=116,.parent=11"
      _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=113,.parent=12"
      _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=114,.parent=13"
      _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=115,.parent=15"
      _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=108,.parent=11"
      _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=105,.parent=12"
      _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=106,.parent=13"
      _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=107,.parent=15"
      _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=112,.parent=11"
      _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=109,.parent=12"
      _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=110,.parent=13"
      _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=111,.parent=15"
      _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=120,.parent=11"
      _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=117,.parent=12"
      _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=118,.parent=13"
      _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=119,.parent=15"
      _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=104,.parent=11"
      _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=101,.parent=12"
      _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=102,.parent=13"
      _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=103,.parent=15"
      _StyleDefs(88)  =   "Splits(0).Columns(14).Style:id=124,.parent=11"
      _StyleDefs(89)  =   "Splits(0).Columns(14).HeadingStyle:id=121,.parent=12"
      _StyleDefs(90)  =   "Splits(0).Columns(14).FooterStyle:id=122,.parent=13"
      _StyleDefs(91)  =   "Splits(0).Columns(14).EditorStyle:id=123,.parent=15"
      _StyleDefs(92)  =   "Splits(0).Columns(15).Style:id=128,.parent=11"
      _StyleDefs(93)  =   "Splits(0).Columns(15).HeadingStyle:id=125,.parent=12"
      _StyleDefs(94)  =   "Splits(0).Columns(15).FooterStyle:id=126,.parent=13"
      _StyleDefs(95)  =   "Splits(0).Columns(15).EditorStyle:id=127,.parent=15"
      _StyleDefs(96)  =   "Splits(0).Columns(16).Style:id=132,.parent=11"
      _StyleDefs(97)  =   "Splits(0).Columns(16).HeadingStyle:id=129,.parent=12"
      _StyleDefs(98)  =   "Splits(0).Columns(16).FooterStyle:id=130,.parent=13"
      _StyleDefs(99)  =   "Splits(0).Columns(16).EditorStyle:id=131,.parent=15"
      _StyleDefs(100) =   "Splits(0).Columns(17).Style:id=144,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(101) =   "Splits(0).Columns(17).HeadingStyle:id=141,.parent=12,.alignment=2"
      _StyleDefs(102) =   "Splits(0).Columns(17).FooterStyle:id=142,.parent=13,.alignment=2"
      _StyleDefs(103) =   "Splits(0).Columns(17).EditorStyle:id=143,.parent=15"
      _StyleDefs(104) =   "Splits(0).Columns(18).Style:id=24,.parent=11"
      _StyleDefs(105) =   "Splits(0).Columns(18).HeadingStyle:id=21,.parent=12"
      _StyleDefs(106) =   "Splits(0).Columns(18).FooterStyle:id=22,.parent=13"
      _StyleDefs(107) =   "Splits(0).Columns(18).EditorStyle:id=23,.parent=15"
      _StyleDefs(108) =   "Splits(0).Columns(19).Style:id=48,.parent=11"
      _StyleDefs(109) =   "Splits(0).Columns(19).HeadingStyle:id=45,.parent=12"
      _StyleDefs(110) =   "Splits(0).Columns(19).FooterStyle:id=46,.parent=13"
      _StyleDefs(111) =   "Splits(0).Columns(19).EditorStyle:id=47,.parent=15"
      _StyleDefs(112) =   "Named:id=29:Normal"
      _StyleDefs(113) =   ":id=29,.parent=0,.bold=0,.fontsize=825,.italic=0,.underline=0,.strikethrough=0"
      _StyleDefs(114) =   ":id=29,.charset=0"
      _StyleDefs(115) =   ":id=29,.fontname=Arial"
      _StyleDefs(116) =   "Named:id=30:Heading"
      _StyleDefs(117) =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(118) =   ":id=30,.wraptext=-1"
      _StyleDefs(119) =   "Named:id=31:Footing"
      _StyleDefs(120) =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(121) =   "Named:id=32:Selected"
      _StyleDefs(122) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(123) =   "Named:id=33:Caption"
      _StyleDefs(124) =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(125) =   "Named:id=34:HighlightRow"
      _StyleDefs(126) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(127) =   "Named:id=35:EvenRow"
      _StyleDefs(128) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(129) =   "Named:id=36:OddRow"
      _StyleDefs(130) =   ":id=36,.parent=29"
      _StyleDefs(131) =   "Named:id=147:RecordSelector"
      _StyleDefs(132) =   ":id=147,.parent=30"
      _StyleDefs(133) =   "Named:id=150:FilterBar"
      _StyleDefs(134) =   ":id=150,.parent=29"
   End
End
Attribute VB_Name = "frmWLPressureDataViewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

#If False Then
   Dim Fields
   Dim index
#End If


Private xGasData As XArrayDBObject.XArrayDB

Private viewer_MaxRow As Long               ' Used by TrueDBGrid for unbound extended mode
Private viewer_MaxCol As Integer            ' Used by TrueDBGrid for unbound extended mode

Public sMustSelectID As String

Private Sub dbgDataView_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid80.StyleDisp)
Dim bOilPoint As Boolean
Dim bGasPoint As Boolean
Dim bWaterPoint As Boolean
Dim bOutlierPoint As Boolean
Dim bSampleTaken As Boolean
Dim bCurrentRun As Boolean

On Error GoTo err_handler

'GoTo exit_sub

  Dim rpos As Long
  rpos = viewer_IndexFromBookmark(Bookmark, 0)

'If rpos = 3 Then RowStyle.ForeColor = vbRed

'If rpos <> -9999 Then
If IsNumeric(Bookmark) Then
   rpos = CLng(Bookmark)
      If xGasData.value(rpos, 12) <> False Then   'Oil_Point
         RowStyle.ForeColor = &H8000&      'Dark Green
      End If
      If xGasData.value(rpos, 13) <> False Then   'Gas_Point
         RowStyle.ForeColor = vbRed
      End If
      If xGasData.value(rpos, 14) <> False Then   'Water_Point
         RowStyle.ForeColor = vbBlue
      End If
      If xGasData.value(rpos, 15) <> False Then   'Outlier_Point
         RowStyle.ForeColor = &H4080&
      End If
      If xGasData.value(rpos, 16) <> False Then   'Sample_Taken
         RowStyle.Font.Bold = True
         RowStyle.BackColor = &H80C0FF
      End If
   'End If
End If
' rs.Bookmark = Bookmark

'  If rpos >= abs_Start Then
'    rs.AbsolutePosition = rpos
'    'If rpos = 50 Then Stop
'  Else
'    Exit Sub
'  End If
'
'   If rs.Fields("WRAuto").Value = lCurrentLoggingRun Then
'      bCurrentRun = True
'   End If
'
'   If Not IsNull(rs.Fields("Oil_Point").Value) Then
'      bOilPoint = rs.Fields("Oil_Point").Value
'   End If
'   If Not IsNull(rs.Fields("Gas_Point").Value) Then
'      bGasPoint = rs.Fields("Gas_Point").Value
'   End If
'   If Not IsNull(rs.Fields("Water_Point").Value) Then
'      bWaterPoint = rs.Fields("Water_Point").Value
'   End If
'   If Not IsNull(rs.Fields("Outlier_Point").Value) Then
'      bOutlierPoint = rs.Fields("Outlier_Point").Value
'   End If
'   If Not IsNull(rs.Fields("Sample_Taken").Value) Then
'      bSampleTaken = rs.Fields("Sample_Taken").Value
'   End If
'
'   If bCurrentRun Then 'rs.Fields("WRAuto").Value = lCurrentLoggingRun Then
'      If bWriteOK Then
'         RowStyle.Locked = False
'         dbgPressures.Style.Locked = RowStyle.Locked
'      Else
'         RowStyle.Locked = True
'         dbgPressures.Style.Locked = RowStyle.Locked
'      End If
'
'      'If rs.AbsolutePosition <> rpos Then
'      '   rs.AbsolutePosition = rpos
'      'End If
'
''      If rs.Fields("Oil_Point").Value = True Then
''         RowStyle.ForeColor = &H8000&      'Dark Green
''      End If
''      If rs.Fields("Gas_Point").Value = True Then
''         RowStyle.ForeColor = vbRed
''      End If
''      If rs.Fields("Water_Point").Value = True Then
''         RowStyle.ForeColor = vbBlue
''      End If
''      If rs.Fields("Outlier_Point").Value = True Then
''         RowStyle.ForeColor = &H4080&
''      End If
''      If rs.Fields("Sample_Taken").Value = True Then
''         RowStyle.Font.Bold = True
''         RowStyle.BackColor = &H80C0FF
''      End If
'   Else
'      RowStyle.Locked = True
'      dbgPressures.Style.Locked = RowStyle.Locked
'
''      If rs.Fields("Oil_Point").Value = True Then
''         RowStyle.ForeColor = &H8000&      'Dark Green
''      End If
''      If rs.Fields("Gas_Point").Value = True Then
''         RowStyle.ForeColor = vbRed
''      End If
''      If rs.Fields("Water_Point").Value = True Then
''         RowStyle.ForeColor = vbBlue
''      End If
''      If rs.Fields("Outlier_Point").Value = True Then
''         RowStyle.ForeColor = &H4080&
''      End If
''      If rs.Fields("Sample_Taken").Value = True Then
''         RowStyle.Font.Bold = True
''         RowStyle.BackColor = &H80C0FF
''      End If
'      'RowStyle.BackColor = vb3DFace '&HD0D0D0 '80C0FF
'   End If
'
'   If bOilPoint Then
'      RowStyle.ForeColor = &H8000&      'Dark Green
'   End If
'   If bGasPoint Then
'      RowStyle.ForeColor = vbRed
'   End If
'   If bWaterPoint Then
'      RowStyle.ForeColor = vbBlue
'   End If
'   If bOutlierPoint Then
'      RowStyle.ForeColor = &H4080&
'   End If
'   If bSampleTaken Then
'      RowStyle.Font.Bold = True
'      RowStyle.BackColor = &H80C0FF
'   End If
'
'   If Not bCurrentRun Then
'      RowStyle.BackColor = vb3DFace '&HD0D0D0 '80C0FF
'   End If
   
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgDataView_FetchRowStyle"
    Resume exit_sub
Resume
End Sub

'YFC 20251027 == Selected Grid for Selected Pressure Graph too
Private Sub dbgDataView_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
   Dim Key As String
   Key = dbgDataView.Columns(4).value
   If Len(Trim(dbgDataView.Columns(7).value)) <> 0 And Len(Trim(dbgDataView.Columns(8).value)) <> 0 Then
       frmWLPressureData.graPressure.SelectionPointDraw CDbl(dbgDataView.Columns(8).value), CDbl(dbgDataView.Columns(7).value), Key
   End If
End Sub

Private Sub Form_Load()
   FontFormControls Me
   
   loadData
End Sub

Private Sub Form_Resize()
   lvwViewer.Move Me.ScaleLeft, Me.ScaleTop, Me.ScaleWidth, Me.ScaleHeight
   'lvwViewer.Move Me.ScaleLeft, Me.ScaleTop, Me.ScaleWidth, Me.ScaleHeight
   dbgDataView.Move Me.ScaleLeft, Me.ScaleTop, Me.ScaleWidth, Me.ScaleHeight
   dbgDataView.ZOrder
   
End Sub


Public Sub loadData()
Dim sSelectSQL As String
Dim sSql As String
Dim lVar As Long
Dim sSelectIDArr() As String

GetData
GoTo exit_sub

''   sSelectIDArr = Split(frmWLPressureData.sSelectID, ",")
''
''   sSelectSQL = ""
''   sSQL = "SELECT W.Well, W.Seq,Wireline_Run_Table.WRAuto, Wireline_Run_Table.Run_Number,Pretest_Number,Pretest_Depth_TVDSS, FSIP_psia, Outlier_Point, Hydrostatic_After_psia "
''   sSQL = sSQL & " ,Suite"
''   sSQL = sSQL & " FROM     (Wireline_Pressure_Data_Table "
''   sSQL = sSQL & "   INNER JOIN Wireline_Run_Table ON Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto) "
''
''   sSQL = sSQL & "   INNER JOIN Wireline_Header_Table ON Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto "
''   sSQL = sSQL & "   INNER JOIN tblSideTrack ST ON Wireline_Header_Table.HoleID = ST.HoleID"
''   sSQL = sSQL & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq"
''
''   'sSQL = sSQL & "         AND Wireline_Header_Table.WHAuto=" & SqlChar(lCurrentLoggingSuite)
'''sSQL = sSQL & " AND Wireline_Run_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
''   For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
''      If Len(sSelectIDArr(lVar)) <> 0 Then
''         If Len(sSelectSQL) <> 0 Then
''            sSelectSQL = sSelectSQL & ","
''         End If
''         sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
''      End If
''   Next lVar
''   If Len(sSelectSQL) <> 0 Then
''      sSQL = sSQL & " WHERE Wireline_Run_Table.WRAuto IN (" & sSelectSQL & ")"
''   Else
''   '   sSQL = sSQL & " WHERE Wireline_Run_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
''   End If
''   sSQL = sSQL & " ORDER BY W.Well,W.Seq,Wireline_Header_Table.WHAuto,Wireline_Run_Table.Seq, Pretest_Number"
''
''
''
''
''Dim objColHeader As MSComctlLib.ColumnHeader
''Dim objListItem As MSComctlLib.ListItem
'''Dim sSQL As String
''Dim ors As ADODB.Recordset
''Dim objListSubItem As MSComctlLib.ListSubItem
''Dim oCU As PDSIUOM.UOM
''
''        'ListView1.ColumnHeaderIcons = 'imgSort
''        lvwViewer.ColumnHeaders.Clear
''        lvwViewer.ListItems.Clear
''        lvwViewer.Visible = True
''
''        lvwViewer.View = lvwReport ''vwDatabase
''        'If ListView1.View = lvwIcon Then
''            lvwViewer.Sorted = False
''        'Else
''        '    ListView1.Sorted = True
''        'End If
''        lvwViewer.Arrange = lvwAutoTop
''        lvwViewer.LabelWrap = True 'False
''        lvwViewer.ToolTipText = ""
''
''        Set objColHeader = lvwViewer.ColumnHeaders.Add(, , "Well", 1440, lvwColumnLeft)
''        Set objColHeader = lvwViewer.ColumnHeaders.Add(, , "Suite", , lvwColumnCenter)
''        Set objColHeader = lvwViewer.ColumnHeaders.Add(, , "Run", , lvwColumnCenter)
''        Set objColHeader = lvwViewer.ColumnHeaders.Add(, , "Pretest #", , lvwColumnCenter)
''        'ListView1.ColumnHeaders.Add , , ""  'Empty one
''
''        lvwViewer.ColumnHeaders.Add , , "TVDSS", , lvwColumnRight ', "imgTable"
''        lvwViewer.ColumnHeaders.Add , , "FSIP", , lvwColumnRight ', "imgTable"
''        lvwViewer.ColumnHeaders.Add , , "Hydrostatic", , lvwColumnRight ', "imgTable"
''
''        DoEvents
''
''
''         Set oCU = New PDSIUOM.UOM
''
''         oCU.Load cnRweb.ConnectionString, Cur_DisplayUnit
''
''         'R{8D0107DA-527F-4CC3-B8D8-CCE816B21979}
'''         sSQL = "SELECT * FROM Wireline_Pressure_Data_Table"
'''         sSQL = sSQL & " WHERE WRAuto = " & SqlChar(Mid$(Node.Key, 2))
'''         sSQL = sSQL & " ORDER BY Pretest_Number "
''         Set ors = New ADODB.Recordset
''         RWEB_Open
''         ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockBatchOptimistic, adCmdText
''         Set ors.ActiveConnection = Nothing
''         RWEB_Close
''
''
''
''           'If (objParentNode.ForeColor = lPubColr) Then
''           '    bDBPublished = True
''           '    Set objMrgArticles = aRep.ReplicationDatabases(sDatabase).MergePublications(sDatabase & "_Pub").MergeArticles
''           'End If
''
''         'Convert UOM
''         ors.MoveFirst
''         Do While Not ors.EOF
''            If Not IsNull(ors.Fields("Pretest_Depth_TVDSS").Value) Then
''               ors.Fields("Pretest_Depth_TVDSS").Value = oCU.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", ors.Fields("Pretest_Depth_TVDSS").Value)
''            End If
''            ors.MoveNext
''         Loop
''
''         ors.MoveFirst
''         Do While Not ors.EOF
''            If Not IsNull(ors.Fields("FSIP_psia").Value) Then
''               ors.Fields("FSIP_psia").Value = oCU.getX("Wireline_Pressure_Data_Table", "FSIP_psia", ors.Fields("FSIP_psia").Value)
''            End If
''            ors.MoveNext
''         Loop
''
''         ors.MoveFirst
''         Do While Not ors.EOF
''            If Not IsNull(ors.Fields("Hydrostatic_After_psia").Value) Then
''               ors.Fields("Hydrostatic_After_psia").Value = oCU.getX("Wireline_Pressure_Data_Table", "Hydrostatic_After_psia", ors.Fields("Hydrostatic_After_psia").Value)
''            End If
''            ors.MoveNext
''         Loop
''
''
''         ors.MoveFirst
''         Do While Not ors.EOF
''           'For Each objTable In objServer.Databases(sDatabase).Tables
''
''            'Set objListItem = ListView1.ListItems.Add() ',  objTable.Name, objTable.Name, "imgTable", "imgTable")
''            If Not IsNull(ors.Fields("Well").Value) Then
''               Set objListItem = lvwViewer.ListItems.Add(, , ors.Fields("Well").Value) ',  objTable.Name, objTable.Name, "imgTable", "imgTable")
''            Else
''               Set objListItem = lvwViewer.ListItems.Add()
''            End If
''   '         If bDBPublished = True Then
''   '             Set objMrgArticle = Nothing
''   '             On Error Resume Next
''   '             Set objMrgArticle = objMrgArticles(objTable.Name)
''   '             On Error GoTo 0
''   '             If Not (objMrgArticle Is Nothing) Then
''   '                 objListItem.Icon = "imgTableShared"
''   '                 objListItem.SmallIcon = "imgTableShared"
''   '             End If
''   '         End If
''
''            'Suite
''            If Not IsNull(ors.Fields("Suite").Value) Then
''               Set objListSubItem = objListItem.ListSubItems.Add(, , ors.Fields("Suite").Value)
''            Else
''               Set objListSubItem = objListItem.ListSubItems.Add()
''            End If
''
''            'Run
''            If Not IsNull(ors.Fields("Run_Number").Value) Then
''               Set objListSubItem = objListItem.ListSubItems.Add(, , ors.Fields("Run_Number").Value)
''            Else
''               Set objListSubItem = objListItem.ListSubItems.Add()
''            End If
''
''            If Not IsNull(ors.Fields("Pretest_Number").Value) Then
''               Set objListSubItem = objListItem.ListSubItems.Add(, , ors.Fields("Pretest_Number").Value)
''            Else
''               Set objListSubItem = objListItem.ListSubItems.Add()
''            End If
''
''            If Not IsNull(ors.Fields("Pretest_Depth_TVDSS").Value) Then
''               Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(ors.Fields("Pretest_Depth_TVDSS").Value, "0.00"))
''            Else
''               Set objListSubItem = objListItem.ListSubItems.Add()
''            End If
''
''            If Not IsNull(ors.Fields("FSIP_psia").Value) Then
''               Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(ors.Fields("FSIP_psia").Value, "0.00"))
''            Else
''               Set objListSubItem = objListItem.ListSubItems.Add()
''            End If
''
''            If Not IsNull(ors.Fields("Hydrostatic_After_psia").Value) Then
''               Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(ors.Fields("Hydrostatic_After_psia").Value, "0.00"))
''            Else
''               Set objListSubItem = objListItem.ListSubItems.Add()
''            End If
''
''            ors.MoveNext
''         Loop

exit_sub:
   Exit Sub
End Sub


Public Sub GetData()
Dim sSelectSQL As String
Dim sSql As String
Dim lVar As Long
Dim sSelectIDArr() As String
Dim oCU As PDSIUOM.UOM
Dim rsData As ADODB.Recordset
Dim sStatusFilter As String

    On Error GoTo err_handler
    
   sSelectIDArr = Split(frmWLPressureData.sSelectID, ",")
   sStatusFilter = frmWLPressureData.sStatusFilter
   
   sSelectSQL = ""
   
'   If frmWLPressureData.CurrentType = "WIRELINEP" Then
'      sSql = "SELECT W.Well, W.Seq,WRT.WRAuto, WRT.Run_Number,Pretest_Number,Pretest_Depth_TVDSS, FSIP_psia, Outlier_Point, Hydrostatic_After_psia "
'      sSql = sSql & " ,Suite,WH.WHAuto,ST.WellType,Mobility,WPD.Comments,Oil_Point,Gas_Point,Water_Point,Outlier_Point,Sample_Taken,Pretest_Result,AnnualPressureBefore,AnnualPressureAfter"
'      sSql = sSql & " FROM     (Wireline_Pressure_Data_Table WPD "
'      sSql = sSql & "   INNER JOIN Wireline_Run_Table WRT ON WPD.WRAuto=WRT.WRAuto) "
'
'      sSql = sSql & "   INNER JOIN Wireline_Header_Table WH ON WRT.WHAuto=WH.WHAuto "
'      sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.HoleID = ST.HoleID"
'      sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq"
'
'      'sSQL = sSQL & "         AND Wireline_Header_Table.WHAuto=" & SqlChar(lCurrentLoggingSuite)
'   'sSQL = sSQL & " AND Wireline_Run_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
'      For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
'         If Len(sSelectIDArr(lVar)) <> 0 Then
'            If Len(sSelectSQL) <> 0 Then
'               sSelectSQL = sSelectSQL & ","
'            End If
'            sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
'         End If
'      Next lVar
'      If Len(sSelectSQL) <> 0 Then
'         sSql = sSql & " WHERE WRT.WRAuto IN (" & sSelectSQL & ")"
'      Else
'      '   sSQL = sSQL & " WHERE Wireline_Run_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
'      End If
'
'      If sStatusFilter <> "" And sStatusFilter <> "<Not Filtered>" Then
'         If Len(sSelectSQL) <> 0 Then
'            sSql = sSql & " AND WPD.Pretest_Result=" & SqlChar(sStatusFilter)
'            If sMustSelectID <> "" Then
'               sSql = sSql & " OR WRT.WRAuto=" & SqlChar(sMustSelectID)
'            End If
'         Else
'            sSql = sSql & " WHERE WPD.Pretest_Result=" & SqlChar(sStatusFilter)
'            If sMustSelectID <> "" Then
'               sSql = sSql & " OR WRT.WRAuto=" & SqlChar(sMustSelectID)
'            End If
'         End If
'      End If
'
'      sSql = sSql & " ORDER BY W.Well,W.Seq,ST.ko_depth,WH.WHAuto,WRT.Seq, Pretest_Number"
'
'   ElseIf frmWLPressureData.CurrentType = "LWDP" Then
'      sSql = "SELECT W.Well, W.Seq,WPD.WRAuto, WH.RunNo as Run_Number,Pretest_Number,Pretest_Depth_TVDSS, FSIP_psia, Outlier_Point, Hydrostatic_After_psia "
'      sSql = sSql & " ,Null as Suite,WH.LWDHeader_ID as WHAuto,ST.WellType,Mobility,WPD.Comments,Oil_Point,Gas_Point,Water_Point,Outlier_Point,Sample_Taken,Pretest_Result,AnnualPressureBefore,AnnualPressureAfter "
'      sSql = sSql & " FROM     Wireline_Pressure_Data_Table WPD "
'      sSql = sSql & "   INNER JOIN LWD_Header WH ON WPD.WRAuto=WH.LWDHeader_ID  "
'      sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.Hole_ID = ST.HoleID  "
'      sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq"
'
'      'sSQL = sSQL & "         AND Wireline_Header_Table.WHAuto=" & SqlChar(lCurrentLoggingSuite)
'   'sSQL = sSQL & " AND Wireline_Run_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
'      For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
'         If Len(sSelectIDArr(lVar)) <> 0 Then
'            If Len(sSelectSQL) <> 0 Then
'               sSelectSQL = sSelectSQL & ","
'            End If
'            sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
'         End If
'      Next lVar
'      If Len(sSelectSQL) <> 0 Then
'         sSql = sSql & " WHERE WPD.WRAuto IN (" & sSelectSQL & ")"
'      Else
'      '   sSQL = sSQL & " WHERE Wireline_Run_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
'      End If
'
'      If sStatusFilter <> "" And sStatusFilter <> "<Not Filtered>" Then
'         If Len(sSelectSQL) <> 0 Then
'            sSql = sSql & " AND WPD.Pretest_Result=" & SqlChar(sStatusFilter)
'            If sMustSelectID <> "" Then
'               sSql = sSql & " OR WPD.WRAuto=" & SqlChar(sMustSelectID)
'            End If
'         Else
'            sSql = sSql & " WHERE WPD.Pretest_Result=" & SqlChar(sStatusFilter)
'            If sMustSelectID <> "" Then
'               sSql = sSql & " OR WPD.WRAuto=" & SqlChar(sMustSelectID)
'            End If
'         End If
'      End If
'
'      sSql = sSql & " ORDER BY W.Well,W.Seq,ST.ko_depth,WH.LWDHeader_ID,WH.Well_ID, Pretest_Number"
'   End If

      sSql = "(SELECT W.Well, W.Seq,WRT.WRAuto, WRT.Run_Number,Pretest_Number,Pretest_Depth_TVDSS, FSIP_psia, Outlier_Point, Hydrostatic_After_psia "
      sSql = sSql & " ,Suite,WH.WHAuto,ST.WellType,Mobility,WPD.Comments,Oil_Point,Gas_Point,Water_Point,Outlier_Point,Sample_Taken,Pretest_Result,AnnualPressureBefore,AnnualPressureAfter"
      sSql = sSql & " FROM     (Wireline_Pressure_Data_Table WPD "
      sSql = sSql & "   INNER JOIN Wireline_Run_Table WRT ON WPD.WRAuto=WRT.WRAuto) "
      sSql = sSql & "   INNER JOIN Wireline_Header_Table WH ON WRT.WHAuto=WH.WHAuto "
      sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.HoleID = ST.HoleID"
      sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq"
   
      For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
         If Len(sSelectIDArr(lVar)) <> 0 Then
            If Len(sSelectSQL) <> 0 Then
               sSelectSQL = sSelectSQL & ","
            End If
            sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
         End If
      Next lVar
      If Len(sSelectSQL) <> 0 Then
         sSql = sSql & " WHERE WRT.WRAuto IN (" & sSelectSQL & ")"
      End If
      
      If sStatusFilter <> "" And sStatusFilter <> "<Not Filtered>" Then
         If Len(sSelectSQL) <> 0 Then
            sSql = sSql & " AND WPD.Pretest_Result=" & SqlChar(sStatusFilter)
            If sMustSelectID <> "" Then
               sSql = sSql & " OR WRT.WRAuto=" & SqlChar(sMustSelectID)
            End If
         Else
            sSql = sSql & " WHERE WPD.Pretest_Result=" & SqlChar(sStatusFilter)
            If sMustSelectID <> "" Then
               sSql = sSql & " OR WRT.WRAuto=" & SqlChar(sMustSelectID)
            End If
         End If
      End If
      
      sSql = sSql & ") UNION ALL ("
      
      'sSql = sSql & " ORDER BY W.Well,W.Seq,ST.ko_depth,WH.WHAuto,WRT.Seq, Pretest_Number"
      
      sSql = sSql & "SELECT W.Well, W.Seq,WPD.WRAuto, Convert(nvarchar(20),WH.RunNo) as Run_Number,Pretest_Number,Pretest_Depth_TVDSS, FSIP_psia, Outlier_Point, Hydrostatic_After_psia "
      sSql = sSql & " ,Null as Suite,WH.LWDHeader_ID as WHAuto,ST.WellType,Mobility,WPD.Comments,Oil_Point,Gas_Point,Water_Point,Outlier_Point,Sample_Taken,Pretest_Result,AnnualPressureBefore,AnnualPressureAfter "
      sSql = sSql & " FROM     Wireline_Pressure_Data_Table WPD "
      sSql = sSql & "   INNER JOIN LWD_Header WH ON WPD.WRAuto=WH.LWDHeader_ID  "
      sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.Hole_ID = ST.HoleID  "
      sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq"
   
      For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
         If Len(sSelectIDArr(lVar)) <> 0 Then
            If Len(sSelectSQL) <> 0 Then
               sSelectSQL = sSelectSQL & ","
            End If
            sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
         End If
      Next lVar
      If Len(sSelectSQL) <> 0 Then
         sSql = sSql & " WHERE WPD.WRAuto IN (" & sSelectSQL & ")"
      End If
      
      If sStatusFilter <> "" And sStatusFilter <> "<Not Filtered>" Then
         If Len(sSelectSQL) <> 0 Then
            sSql = sSql & " AND WPD.Pretest_Result=" & SqlChar(sStatusFilter)
            If sMustSelectID <> "" Then
               sSql = sSql & " OR WPD.WRAuto=" & SqlChar(sMustSelectID)
            End If
         Else
            sSql = sSql & " WHERE WPD.Pretest_Result=" & SqlChar(sStatusFilter)
            If sMustSelectID <> "" Then
               sSql = sSql & " OR WPD.WRAuto=" & SqlChar(sMustSelectID)
            End If
         End If
      End If
      
      sSql = sSql & " ) "
      sSql = sSql & " ORDER BY W.Well, Suite, WRT.Run_Number, Pretest_Number "
      
      'sSql = sSql & " ORDER BY W.Well,W.Seq,ST.ko_depth,WH.LWDHeader_ID,WH.Well_ID, Pretest_Number"
      
      
      
   
    
   Set oCU = New PDSIUOM.UOM
   
   oCU.Load cnRweb.connectionString, Cur_DisplayUnit
    
    'Make sure connection is ok
    RWEB_Open
    
    'Clear Recordset if it is already set
    Set rsData = Nothing
            
    Set rsData = New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    'rsData.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    rsData.open sSql, cnRweb, adOpenForwardOnly, adLockBatchOptimistic, adCmdText
    Set rsData.ActiveConnection = Nothing
    RWEB_Close
    
    
    'First Read in the Data from the Recordset into the XArrayDB
    viewer_MaxRow = rsData.RecordCount
    viewer_MaxCol = 19
    If viewer_MaxRow > 0 Then
        rsData.MoveFirst
        Set xGasData = New XArrayDB
        xGasData.ReDim 0, viewer_MaxRow - 1, 0, viewer_MaxCol
        For lVar = 1 To viewer_MaxRow
'            dC1 = IIf(IsNull(rsData.Fields("C1").Value), 0, rsData.Fields("C1").Value)
'            dC2 = IIf(IsNull(rsData.Fields("C2").Value), 0, rsData.Fields("C2").Value)
'            dC3 = IIf(IsNull(rsData.Fields("C3").Value), 0, rsData.Fields("C3").Value)
'            diC4 = IIf(IsNull(rsData.Fields("iC4").Value), 0, rsData.Fields("iC4").Value)
'            dnC4 = IIf(IsNull(rsData.Fields("nC4").Value), 0, rsData.Fields("nC4").Value)
'            diC5 = IIf(IsNull(rsData.Fields("iC5").Value), 0, rsData.Fields("iC5").Value)
'            dnC5 = IIf(IsNull(rsData.Fields("nC5").Value), 0, rsData.Fields("nC5").Value)
        
            xGasData.value(lVar - 1, 0) = rsData.Fields("Well").value
            If rsData.Fields("WellType").value <> "Main" Then
               xGasData.value(lVar - 1, 0) = xGasData.value(lVar - 1, 0) & " " & rsData.Fields("WellType").value
            End If
            xGasData.value(lVar - 1, 0) = xGasData.value(lVar - 1, 0) & vbLf
            If IsNull(rsData.Fields("Suite").value) Then
               xGasData.value(lVar - 1, 0) = xGasData.value(lVar - 1, 0) & "Run: " & rsData.Fields("Run_Number").value
            Else
               xGasData.value(lVar - 1, 0) = xGasData.value(lVar - 1, 0) & "Suite: " & rsData.Fields("Suite").value & vbLf & "Run: " & rsData.Fields("Run_Number").value
            End If
            'xGasData.value(lVar - 1, 0) = xGasData.value(lVar - 1, 0) & "Suite: " & IIf(IsNull(rsData.fields("Suite").value), "None", rsData.fields("Suite").value) & vbLf & "Run: " & rsData.fields("Run_Number").value
            
            xGasData.value(lVar - 1, 1) = rsData.Fields("WellType").value
            xGasData.value(lVar - 1, 2) = rsData.Fields("WHAuto").value
            xGasData.value(lVar - 1, 3) = rsData.Fields("Suite").value
            xGasData.value(lVar - 1, 4) = rsData.Fields("WRAuto").value
            xGasData.value(lVar - 1, 5) = rsData.Fields("Run_Number").value
            xGasData.value(lVar - 1, 6) = IIf(IsNull(rsData.Fields("Pretest_Number").value), "", rsData.Fields("Pretest_Number").value)
            xGasData.value(lVar - 1, 7) = IIf(IsNull(rsData.Fields("Pretest_Depth_TVDSS").value), "", rsData.Fields("Pretest_Depth_TVDSS").value)
            xGasData.value(lVar - 1, 8) = IIf(IsNull(rsData.Fields("FSIP_psia").value), "", rsData.Fields("FSIP_psia").value)
            xGasData.value(lVar - 1, 9) = IIf(IsNull(rsData.Fields("Hydrostatic_After_psia").value), "", rsData.Fields("Hydrostatic_After_psia").value)
            xGasData.value(lVar - 1, 10) = IIf(IsNull(rsData.Fields("Mobility").value), "", rsData.Fields("Mobility").value)
            xGasData.value(lVar - 1, 11) = IIf(IsNull(rsData.Fields("Pretest_Result").value), "", rsData.Fields("Pretest_Result").value)
            
            xGasData.value(lVar - 1, 12) = IIf(IsNull(rsData.Fields("Gas_Point").value), False, rsData.Fields("Oil_Point").value)
            xGasData.value(lVar - 1, 13) = IIf(IsNull(rsData.Fields("Water_Point").value), False, rsData.Fields("Gas_Point").value)
            xGasData.value(lVar - 1, 14) = IIf(IsNull(rsData.Fields("Water_Point").value), False, rsData.Fields("Water_Point").value)
            xGasData.value(lVar - 1, 15) = IIf(IsNull(rsData.Fields("Outlier_Point").value), False, rsData.Fields("Outlier_Point").value)
            xGasData.value(lVar - 1, 16) = IIf(IsNull(rsData.Fields("Sample_Taken").value), False, rsData.Fields("Sample_Taken").value)
            xGasData.value(lVar - 1, 17) = IIf(IsNull(rsData.Fields("Comments").value), "", rsData.Fields("Comments").value)
            xGasData.value(lVar - 1, 18) = IIf(IsNull(rsData.Fields("AnnualPressureBefore").value), "", rsData.Fields("AnnualPressureBefore").value)
            xGasData.value(lVar - 1, 19) = IIf(IsNull(rsData.Fields("AnnualPressureAfter").value), "", rsData.Fields("AnnualPressureAfter").value)
            
            
'Oil_Point,Gas_Point,Water_Point,Outlier_Point,Sample_Taken
'xGasData.Value(iLoop - 1, 7) = diC5
            'xGasData.Value(iLoop - 1, 8) = dnC5
           rsData.MoveNext
        Next
        
        'Now Convert the XArrayDB Data to the required output Unit.
'         For lCol = 0 To MaxCol - 1
'            If sFld <> "" Then
               'sFmt = "0.00"
                For lVar = 0 To viewer_MaxRow - 1
                    xGasData.value(lVar, 7) = Format(oCU.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", xGasData.value(lVar, 7)), "0.00")
                Next
                For lVar = 0 To viewer_MaxRow - 1
                    xGasData.value(lVar, 8) = Format(oCU.getX("Wireline_Pressure_Data_Table", "FSIP_psia", xGasData.value(lVar, 8)), "0.00")
                Next
                For lVar = 0 To viewer_MaxRow - 1
                    xGasData.value(lVar, 9) = Format(oCU.getX("Wireline_Pressure_Data_Table", "Hydrostatic_After_psia", xGasData.value(lVar, 9)), "0.00")
                Next
                For lVar = 0 To viewer_MaxRow - 1
                    xGasData.value(lVar, 10) = Format(oCU.getX("Wireline_Pressure_Data_Table", "Mobility", xGasData.value(lVar, 10)), "0.00")
                Next
                For lVar = 0 To viewer_MaxRow - 1
                    xGasData.value(lVar, 18) = Format(oCU.getX("Wireline_Pressure_Data_Table", "AnnualPressureBefore", xGasData.value(lVar, 18)), "0.00")
                Next
                For lVar = 0 To viewer_MaxRow - 1
                    xGasData.value(lVar, 19) = Format(oCU.getX("Wireline_Pressure_Data_Table", "AnnualPressureAfter", xGasData.value(lVar, 19)), "0.00")
                Next
'            End If
'        Next
        
        'Now Convert the XArrayDB Data to the required output Unit.
'         For lCol = 0 To MaxCol - 1
'            sFmt = "0"
'            sFld = ""
'            Select Case lCol
'               Case 0
'                  sFld = "LagDepthMD"
'                  sFmt = "0.0"
'               Case 1
'                  sFld = "TotalGas"
'                  sLabel = cu.Label("tblMLGasData", sFld)
'                  If sLabel = "%" Or (sLabel = "volpercent") Then
'                     sFmt = "0.000"
'                  Else
'                     sFmt = "0.0"
'                  End If
'               Case 2
'                  sFld = "C1"
'                  sLabel = cu.Label("tblMLGasData", sFld)
'                  If sLabel = "%" Or (sLabel = "volpercent") Then
'                     sFmt = "0.0000"
'                  Else
'                     sFmt = "0"
'                  End If
'               Case 3
'                  sFld = "C2"
'                  sLabel = cu.Label("tblMLGasData", sFld)
'                  If sLabel = "%" Or (sLabel = "volpercent") Then
'                     sFmt = "0.0000"
'                  Else
'                     sFmt = "0"
'                  End If
'               Case 4
'                  sFld = "C3"
'                  sLabel = cu.Label("tblMLGasData", sFld)
'                  If sLabel = "%" Or (sLabel = "volpercent") Then
'                     sFmt = "0.0000"
'                  Else
'                     sFmt = "0"
'                  End If
'               Case 5
'                  sFld = "iC4"
'                  sLabel = cu.Label("tblMLGasData", sFld)
'                  If sLabel = "%" Or (sLabel = "volpercent") Then
'                     sFmt = "0.0000"
'                  Else
'                     sFmt = "0"
'                  End If
'               Case 6
'                  sFld = "nC4"
'                  sLabel = cu.Label("tblMLGasData", sFld)
'                  If sLabel = "%" Or (sLabel = "volpercent") Then
'                     sFmt = "0.0000"
'                  Else
'                     sFmt = "0"
'                  End If
'               Case 7
'                  sFld = "iC5"
'                  sLabel = cu.Label("tblMLGasData", sFld)
'                  If sLabel = "%" Or (sLabel = "volpercent") Then
'                     sFmt = "0.0000"
'                  Else
'                     sFmt = "0"
'                  End If
'               Case 8
'                  sFld = "nC5"
'                  sLabel = cu.Label("tblMLGasData", sFld)
'                  If sLabel = "%" Or (sLabel = "volpercent") Then
'                     sFmt = "0.0000"
'                  Else
'                     sFmt = "0"
'                  End If
''                Case 9
''                    sFld = "C6"
''                    sFmt = "0"
'            End Select
'
'            If sFld <> "" Then
'                For iLoop = 0 To MaxRow - 1
'                    xGasData.Value(iLoop, lCol) = Format(cu.getX("tblMLGasData", sFld, xGasData.Value(iLoop, lCol)), sFmt)
'                Next
'            End If
'        Next
      
      dbgDataView.Array = xGasData
      dbgDataView.ReBind
    End If
    
   dbgDataView.FetchRowStyle = True

   dbgDataView.Columns(18).Order = dbgDataView.Columns(9).Order + 1
   dbgDataView.Columns(19).Order = dbgDataView.Columns(9).Order + 2
    

   dbgDataView.Splits(0).Columns(0).Merge = dbgMergeFree   'True  'Well Name
   dbgDataView.Splits(0).Columns(1).Merge = dbgMergeFree   'True  'WellType
   dbgDataView.Splits(0).Columns(2).Merge = dbgMergeFree   'True  'SuiteID
   dbgDataView.Splits(0).Columns(3).Merge = dbgMergeFree   'True  'Suite
   dbgDataView.Splits(0).Columns(4).Merge = dbgMergeFree   'True  'RunID
   dbgDataView.Splits(0).Columns(5).Merge = dbgMergeFree   'True  'Run
    
   dbgDataView.Splits(0).Columns(1).Visible = False
   dbgDataView.Splits(0).Columns(2).Visible = False
   dbgDataView.Splits(0).Columns(3).Visible = False
   dbgDataView.Splits(0).Columns(4).Visible = False
   'dbgDataView.Splits(0).Columns(5).Visible = False
    
   dbgDataView.Columns(1).AllowSizing = False
   dbgDataView.Columns(2).AllowSizing = False
   dbgDataView.Columns(3).AllowSizing = False
   dbgDataView.Columns(4).AllowSizing = False
   'dbgDataView.Columns(5).AllowSizing = False

   dbgDataView.Columns(6).Caption = "Pretest Number"
   dbgDataView.Columns(7).Caption = "Pretest Depth"
   dbgDataView.Columns(8).Caption = "FSIP"
   dbgDataView.Columns(9).Caption = "Hydro. After"
   dbgDataView.Columns(10).Caption = "Mobility"
   dbgDataView.Columns(11).Caption = "Status"
   dbgDataView.Columns(17).Caption = "Comments"
    
   dbgDataView.Columns(12).Caption = "Oil"
   dbgDataView.Columns(13).Caption = "Gas"
   dbgDataView.Columns(14).Caption = "Water"
   dbgDataView.Columns(15).Caption = "Outlier"
   dbgDataView.Columns(16).Caption = "Sample"
    
   dbgDataView.Splits(0).Columns(12).Visible = False
   dbgDataView.Splits(0).Columns(13).Visible = False
   dbgDataView.Splits(0).Columns(14).Visible = False
   dbgDataView.Splits(0).Columns(15).Visible = False
   dbgDataView.Splits(0).Columns(16).Visible = False

   dbgDataView.Columns(12).AllowSizing = False
   dbgDataView.Columns(13).AllowSizing = False
   dbgDataView.Columns(14).AllowSizing = False
   dbgDataView.Columns(15).AllowSizing = False
   dbgDataView.Columns(16).AllowSizing = False
    
   If frmWLPressureData.CurrentType = SWIRELINE Then
      dbgDataView.Columns(9).Visible = True
      dbgDataView.Columns(17).Visible = True
      dbgDataView.Columns(18).Visible = False
      dbgDataView.Columns(19).Visible = False
      
      
      dbgDataView.Columns(9).AllowSizing = True
      dbgDataView.Columns(17).AllowSizing = True
      dbgDataView.Columns(18).AllowSizing = False
      dbgDataView.Columns(19).AllowSizing = False
      
   ElseIf frmWLPressureData.CurrentType = SLWD Then
      dbgDataView.Columns(9).Visible = False
      dbgDataView.Columns(11).Visible = False
      dbgDataView.Columns(18).Visible = True
      dbgDataView.Columns(19).Visible = True
      
      
      dbgDataView.Columns(9).AllowSizing = False
      dbgDataView.Columns(11).AllowSizing = False
      dbgDataView.Columns(18).AllowSizing = True
      dbgDataView.Columns(19).AllowSizing = True
   End If
   
    
Me.Font = dbgDataView.Style.Font
dbgDataView.RowHeight = Me.TextHeight("FontHeight")

'    If MaxRow > 0 Then
'        If RecordId <> "" Then
'            rsData.MoveFirst
'            rsData.Find "MLDAuto = " & SqlChar(RecordId)
'            If rsData.EOF Then rsData.MoveLast
'
'        Else
'            rsData.MoveLast
'        End If
'        tdbgDrillingData.Bookmark = MakeBookmark(rsData.AbsolutePosition)
'    End If
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".GetData"
  Resume Next 'exit_sub
End Sub


Private Sub Form_Unload(Cancel As Integer)
   frmWLPressureData.Close_DataViewer
End Sub



Private Function viewer_IndexFromBookmark(Bookmark As Variant, OffSet As Long) As Long
' This support function is used only by the remaining
' (tdbg) support functions. It is not used directly by the
' unbound events.

' IndexFromBookmark computes the row index that
' corresponds to a row that is (Offset) rows from the
' row specified by the Bookmark parameter. For example,
' if Bookmark refers to the index 50 of the dataset
' array and Offset = -10, then IndexFromBookmark will
' return 50 + (-10), or 40. Thus to get the index of

' the row specified by the bookmark itself, call
' IndexFromBookmark with an Offset of 0. If the given
' Bookmark is Null, it refers to BOF or EOF. If
' Offset < 0, the grid is requesting rows before the
' row specified by Bookmark, and so we must be at EOF
' because prior rows do not exist for BOF. Conversely,
' if Offset > 0, we are at BOF.
    
    Dim index As Long
    
    If IsNull(Bookmark) Then
        If OffSet < 0 Then
            ' Bookmark refers to EOF. Since (MaxRow - 1)
            ' is the index of the last record, we can use
            ' an index of (MaxRow) to represent EOF.
            index = viewer_MaxRow + OffSet + abs_Start
        Else
            ' Bookmark refers to BOF. Since 0 is the index
            ' of the first record, we can use an index of
            ' -1 to represent BOF.
            index = -1 + OffSet + abs_Start
        End If
    Else
        ' Convert string to long integer
        index = val(Bookmark) + OffSet
    End If
    

' Check to see if the row index is valid:
'   (0 <= Index < MaxRow).
' If not, set it to a large negative number to
' indicate that it is invalid.
    If index >= abs_Start And index < viewer_MaxRow + abs_Start Then
       viewer_IndexFromBookmark = index
    Else
       viewer_IndexFromBookmark = -9999
    End If
End Function

