VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmGas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "View Gas"
   ClientHeight    =   6705
   ClientLeft      =   1095
   ClientTop       =   1650
   ClientWidth     =   11070
   ControlBox      =   0   'False
   HelpContextID   =   51
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6705
   ScaleWidth      =   11070
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnPickIntervals 
      Caption         =   "Pick &Intervals..."
      Height          =   375
      Left            =   5490
      TabIndex        =   6
      Top             =   6240
      Width           =   1425
   End
   Begin VB.CommandButton btnAddPeaks 
      Caption         =   "Add &Peaks..."
      Height          =   375
      Left            =   4290
      TabIndex        =   5
      Top             =   6240
      Width           =   1095
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   2640
      TabIndex        =   4
      Top             =   6240
      Width           =   1095
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1440
      TabIndex        =   3
      Top             =   6240
      Width           =   1095
   End
   Begin VB.CommandButton btnAddNew 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   6240
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   9600
      TabIndex        =   0
      Top             =   6240
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      Caption         =   "Gas Selection"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6045
      Left            =   120
      TabIndex        =   1
      Top             =   90
      Width           =   10815
      Begin TrueDBGrid80.TDBGrid dbgGas 
         Height          =   5685
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   10575
         _ExtentX        =   18653
         _ExtentY        =   10028
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Date"
         Columns(0).DataField=   "Date"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Sequence"
         Columns(1).DataField=   "Sequence"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Gas Top Depth (x)"
         Columns(2).DataField=   "Gas Top Depth"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Gas Bottom Depth (x)"
         Columns(3).DataField=   "Gas Bottom Depth"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Gas Type"
         Columns(4).DataField=   "Gas Type"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Total Gas (x)"
         Columns(5).DataField=   "Total Gas"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "C1 (x)"
         Columns(6).DataField=   "C1"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "C2 (x)"
         Columns(7).DataField=   "C2"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "C3 (x)"
         Columns(8).DataField=   "C3"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "iC4 (x)"
         Columns(9).DataField=   "iC4"
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "nC4 (x)"
         Columns(10).DataField=   "nC4"
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "iC5 (x)"
         Columns(11).DataField=   "iC5"
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "nC5 (x)"
         Columns(12).DataField=   "nC5"
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "Ratio C1 Total"
         Columns(13).DataField=   "Ratio C1 Total"
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(14)._VlistStyle=   0
         Columns(14)._MaxComboItems=   5
         Columns(14).Caption=   "Ratio C2 Total"
         Columns(14).DataField=   "Ratio C2 Total"
         Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(15)._VlistStyle=   0
         Columns(15)._MaxComboItems=   5
         Columns(15).Caption=   "Ratio C3 Total"
         Columns(15).DataField=   "Ratio C3 Total"
         Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(16)._VlistStyle=   0
         Columns(16)._MaxComboItems=   5
         Columns(16).Caption=   "Ratio iC4nC4 Total"
         Columns(16).DataField=   "Ratio iC4nC4 Total"
         Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(17)._VlistStyle=   0
         Columns(17)._MaxComboItems=   5
         Columns(17).Caption=   "Ratio iC5nC5 Total"
         Columns(17).DataField=   "Ratio iC5nC5 Total"
         Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(18)._VlistStyle=   0
         Columns(18)._MaxComboItems=   5
         Columns(18).Caption=   "Wh"
         Columns(18).DataField=   "Wh"
         Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(19)._VlistStyle=   0
         Columns(19)._MaxComboItems=   5
         Columns(19).Caption=   "Bh"
         Columns(19).DataField=   "Bh"
         Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(20)._VlistStyle=   0
         Columns(20)._MaxComboItems=   5
         Columns(20).Caption=   "Ch"
         Columns(20).DataField=   "Ch"
         Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(21)._VlistStyle=   0
         Columns(21)._MaxComboItems=   5
         Columns(21).Caption=   "Remarks"
         Columns(21).DataField=   ""
         Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   22
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=22"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2593"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2514"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=2"
         Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
         Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(8)=   "Column(1).Width=1535"
         Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1455"
         Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=2"
         Splits(0)._ColumnProps(13)=   "Column(1).Visible=0"
         Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(15)=   "Column(2).Width=2196"
         Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=2117"
         Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=8193"
         Splits(0)._ColumnProps(20)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(21)=   "Column(3).Width=2196"
         Splits(0)._ColumnProps(22)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._WidthInPix=2117"
         Splits(0)._ColumnProps(24)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(25)=   "Column(3)._ColStyle=8193"
         Splits(0)._ColumnProps(26)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(27)=   "Column(4).Width=1799"
         Splits(0)._ColumnProps(28)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._WidthInPix=1720"
         Splits(0)._ColumnProps(30)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(31)=   "Column(4)._ColStyle=8193"
         Splits(0)._ColumnProps(32)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(33)=   "Column(5).Width=1905"
         Splits(0)._ColumnProps(34)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._WidthInPix=1826"
         Splits(0)._ColumnProps(36)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(37)=   "Column(5)._ColStyle=8193"
         Splits(0)._ColumnProps(38)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(39)=   "Column(6).Width=1826"
         Splits(0)._ColumnProps(40)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(41)=   "Column(6)._WidthInPix=1746"
         Splits(0)._ColumnProps(42)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(43)=   "Column(6)._ColStyle=8193"
         Splits(0)._ColumnProps(44)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(45)=   "Column(7).Width=1614"
         Splits(0)._ColumnProps(46)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(47)=   "Column(7)._WidthInPix=1535"
         Splits(0)._ColumnProps(48)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(49)=   "Column(7)._ColStyle=8193"
         Splits(0)._ColumnProps(50)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(51)=   "Column(8).Width=1667"
         Splits(0)._ColumnProps(52)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(53)=   "Column(8)._WidthInPix=1588"
         Splits(0)._ColumnProps(54)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(55)=   "Column(8)._ColStyle=8193"
         Splits(0)._ColumnProps(56)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(57)=   "Column(9).Width=1905"
         Splits(0)._ColumnProps(58)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(59)=   "Column(9)._WidthInPix=1826"
         Splits(0)._ColumnProps(60)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(61)=   "Column(9)._ColStyle=8193"
         Splits(0)._ColumnProps(62)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(63)=   "Column(10).Width=1773"
         Splits(0)._ColumnProps(64)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(65)=   "Column(10)._WidthInPix=1693"
         Splits(0)._ColumnProps(66)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(67)=   "Column(10)._ColStyle=8193"
         Splits(0)._ColumnProps(68)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(69)=   "Column(11).Width=1244"
         Splits(0)._ColumnProps(70)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(71)=   "Column(11)._WidthInPix=1164"
         Splits(0)._ColumnProps(72)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(73)=   "Column(11)._ColStyle=8193"
         Splits(0)._ColumnProps(74)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(75)=   "Column(12).Width=1799"
         Splits(0)._ColumnProps(76)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(77)=   "Column(12)._WidthInPix=1720"
         Splits(0)._ColumnProps(78)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(79)=   "Column(12)._ColStyle=8193"
         Splits(0)._ColumnProps(80)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(81)=   "Column(13).Width=2725"
         Splits(0)._ColumnProps(82)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(83)=   "Column(13)._WidthInPix=2646"
         Splits(0)._ColumnProps(84)=   "Column(13)._EditAlways=0"
         Splits(0)._ColumnProps(85)=   "Column(13)._ColStyle=8193"
         Splits(0)._ColumnProps(86)=   "Column(13).Order=14"
         Splits(0)._ColumnProps(87)=   "Column(14).Width=2725"
         Splits(0)._ColumnProps(88)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(89)=   "Column(14)._WidthInPix=2646"
         Splits(0)._ColumnProps(90)=   "Column(14)._EditAlways=0"
         Splits(0)._ColumnProps(91)=   "Column(14)._ColStyle=8193"
         Splits(0)._ColumnProps(92)=   "Column(14).Order=15"
         Splits(0)._ColumnProps(93)=   "Column(15).Width=2725"
         Splits(0)._ColumnProps(94)=   "Column(15).DividerColor=0"
         Splits(0)._ColumnProps(95)=   "Column(15)._WidthInPix=2646"
         Splits(0)._ColumnProps(96)=   "Column(15)._EditAlways=0"
         Splits(0)._ColumnProps(97)=   "Column(15)._ColStyle=8193"
         Splits(0)._ColumnProps(98)=   "Column(15).Order=16"
         Splits(0)._ColumnProps(99)=   "Column(16).Width=2725"
         Splits(0)._ColumnProps(100)=   "Column(16).DividerColor=0"
         Splits(0)._ColumnProps(101)=   "Column(16)._WidthInPix=2646"
         Splits(0)._ColumnProps(102)=   "Column(16)._EditAlways=0"
         Splits(0)._ColumnProps(103)=   "Column(16)._ColStyle=8193"
         Splits(0)._ColumnProps(104)=   "Column(16).Order=17"
         Splits(0)._ColumnProps(105)=   "Column(17).Width=2725"
         Splits(0)._ColumnProps(106)=   "Column(17).DividerColor=0"
         Splits(0)._ColumnProps(107)=   "Column(17)._WidthInPix=2646"
         Splits(0)._ColumnProps(108)=   "Column(17)._EditAlways=0"
         Splits(0)._ColumnProps(109)=   "Column(17)._ColStyle=8193"
         Splits(0)._ColumnProps(110)=   "Column(17).Order=18"
         Splits(0)._ColumnProps(111)=   "Column(18).Width=3201"
         Splits(0)._ColumnProps(112)=   "Column(18).DividerColor=0"
         Splits(0)._ColumnProps(113)=   "Column(18)._WidthInPix=3122"
         Splits(0)._ColumnProps(114)=   "Column(18)._EditAlways=0"
         Splits(0)._ColumnProps(115)=   "Column(18)._ColStyle=8193"
         Splits(0)._ColumnProps(116)=   "Column(18).Order=19"
         Splits(0)._ColumnProps(117)=   "Column(19).Width=3598"
         Splits(0)._ColumnProps(118)=   "Column(19).DividerColor=0"
         Splits(0)._ColumnProps(119)=   "Column(19)._WidthInPix=3519"
         Splits(0)._ColumnProps(120)=   "Column(19)._EditAlways=0"
         Splits(0)._ColumnProps(121)=   "Column(19)._ColStyle=8193"
         Splits(0)._ColumnProps(122)=   "Column(19).Order=20"
         Splits(0)._ColumnProps(123)=   "Column(20).Width=2117"
         Splits(0)._ColumnProps(124)=   "Column(20).DividerColor=0"
         Splits(0)._ColumnProps(125)=   "Column(20)._WidthInPix=2037"
         Splits(0)._ColumnProps(126)=   "Column(20)._EditAlways=0"
         Splits(0)._ColumnProps(127)=   "Column(20)._ColStyle=8193"
         Splits(0)._ColumnProps(128)=   "Column(20).Order=21"
         Splits(0)._ColumnProps(129)=   "Column(21).Width=8625"
         Splits(0)._ColumnProps(130)=   "Column(21).DividerColor=0"
         Splits(0)._ColumnProps(131)=   "Column(21)._WidthInPix=8546"
         Splits(0)._ColumnProps(132)=   "Column(21)._EditAlways=0"
         Splits(0)._ColumnProps(133)=   "Column(21).Order=22"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=131,.parent=2,.namedParent=133"
         _StyleDefs(21)  =   "FilterBarStyle:id=134,.parent=1,.namedParent=136"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=132,.parent=131"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=135,.parent=134"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=28,.parent=37,.alignment=1,.locked=0"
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
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=74,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=71,.parent=38,.alignment=3"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=72,.parent=39,.alignment=3"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=73,.parent=41"
         _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=78,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=75,.parent=38,.alignment=3"
         _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=76,.parent=39,.alignment=3"
         _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=77,.parent=41"
         _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=82,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=79,.parent=38,.alignment=3"
         _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=80,.parent=39,.alignment=3"
         _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=81,.parent=41"
         _StyleDefs(74)  =   "Splits(0).Columns(10).Style:id=86,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(75)  =   "Splits(0).Columns(10).HeadingStyle:id=83,.parent=38,.alignment=3"
         _StyleDefs(76)  =   "Splits(0).Columns(10).FooterStyle:id=84,.parent=39,.alignment=3"
         _StyleDefs(77)  =   "Splits(0).Columns(10).EditorStyle:id=85,.parent=41"
         _StyleDefs(78)  =   "Splits(0).Columns(11).Style:id=90,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(79)  =   "Splits(0).Columns(11).HeadingStyle:id=87,.parent=38,.alignment=3"
         _StyleDefs(80)  =   "Splits(0).Columns(11).FooterStyle:id=88,.parent=39,.alignment=3"
         _StyleDefs(81)  =   "Splits(0).Columns(11).EditorStyle:id=89,.parent=41"
         _StyleDefs(82)  =   "Splits(0).Columns(12).Style:id=94,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(83)  =   "Splits(0).Columns(12).HeadingStyle:id=91,.parent=38,.alignment=3"
         _StyleDefs(84)  =   "Splits(0).Columns(12).FooterStyle:id=92,.parent=39,.alignment=3"
         _StyleDefs(85)  =   "Splits(0).Columns(12).EditorStyle:id=93,.parent=41"
         _StyleDefs(86)  =   "Splits(0).Columns(13).Style:id=98,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(87)  =   "Splits(0).Columns(13).HeadingStyle:id=95,.parent=38,.alignment=3"
         _StyleDefs(88)  =   "Splits(0).Columns(13).FooterStyle:id=96,.parent=39,.alignment=3"
         _StyleDefs(89)  =   "Splits(0).Columns(13).EditorStyle:id=97,.parent=41"
         _StyleDefs(90)  =   "Splits(0).Columns(14).Style:id=102,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(91)  =   "Splits(0).Columns(14).HeadingStyle:id=99,.parent=38,.alignment=3"
         _StyleDefs(92)  =   "Splits(0).Columns(14).FooterStyle:id=100,.parent=39,.alignment=3"
         _StyleDefs(93)  =   "Splits(0).Columns(14).EditorStyle:id=101,.parent=41"
         _StyleDefs(94)  =   "Splits(0).Columns(15).Style:id=106,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(95)  =   "Splits(0).Columns(15).HeadingStyle:id=103,.parent=38,.alignment=3"
         _StyleDefs(96)  =   "Splits(0).Columns(15).FooterStyle:id=104,.parent=39,.alignment=3"
         _StyleDefs(97)  =   "Splits(0).Columns(15).EditorStyle:id=105,.parent=41"
         _StyleDefs(98)  =   "Splits(0).Columns(16).Style:id=110,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(99)  =   "Splits(0).Columns(16).HeadingStyle:id=107,.parent=38,.alignment=3"
         _StyleDefs(100) =   "Splits(0).Columns(16).FooterStyle:id=108,.parent=39,.alignment=3"
         _StyleDefs(101) =   "Splits(0).Columns(16).EditorStyle:id=109,.parent=41"
         _StyleDefs(102) =   "Splits(0).Columns(17).Style:id=114,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(103) =   "Splits(0).Columns(17).HeadingStyle:id=111,.parent=38,.alignment=3"
         _StyleDefs(104) =   "Splits(0).Columns(17).FooterStyle:id=112,.parent=39,.alignment=3"
         _StyleDefs(105) =   "Splits(0).Columns(17).EditorStyle:id=113,.parent=41"
         _StyleDefs(106) =   "Splits(0).Columns(18).Style:id=118,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(107) =   "Splits(0).Columns(18).HeadingStyle:id=115,.parent=38,.alignment=3"
         _StyleDefs(108) =   "Splits(0).Columns(18).FooterStyle:id=116,.parent=39,.alignment=3"
         _StyleDefs(109) =   "Splits(0).Columns(18).EditorStyle:id=117,.parent=41"
         _StyleDefs(110) =   "Splits(0).Columns(19).Style:id=122,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(111) =   "Splits(0).Columns(19).HeadingStyle:id=119,.parent=38,.alignment=3"
         _StyleDefs(112) =   "Splits(0).Columns(19).FooterStyle:id=120,.parent=39,.alignment=3"
         _StyleDefs(113) =   "Splits(0).Columns(19).EditorStyle:id=121,.parent=41"
         _StyleDefs(114) =   "Splits(0).Columns(20).Style:id=126,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(115) =   "Splits(0).Columns(20).HeadingStyle:id=123,.parent=38,.alignment=3"
         _StyleDefs(116) =   "Splits(0).Columns(20).FooterStyle:id=124,.parent=39,.alignment=3"
         _StyleDefs(117) =   "Splits(0).Columns(20).EditorStyle:id=125,.parent=41"
         _StyleDefs(118) =   "Splits(0).Columns(21).Style:id=130,.parent=37"
         _StyleDefs(119) =   "Splits(0).Columns(21).HeadingStyle:id=127,.parent=38"
         _StyleDefs(120) =   "Splits(0).Columns(21).FooterStyle:id=128,.parent=39"
         _StyleDefs(121) =   "Splits(0).Columns(21).EditorStyle:id=129,.parent=41"
         _StyleDefs(122) =   "Named:id=29:Normal"
         _StyleDefs(123) =   ":id=29,.parent=0"
         _StyleDefs(124) =   "Named:id=30:Heading"
         _StyleDefs(125) =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(126) =   ":id=30,.wraptext=-1"
         _StyleDefs(127) =   "Named:id=31:Footing"
         _StyleDefs(128) =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(129) =   "Named:id=32:Selected"
         _StyleDefs(130) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(131) =   "Named:id=33:Caption"
         _StyleDefs(132) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(133) =   "Named:id=34:HighlightRow"
         _StyleDefs(134) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(135) =   "Named:id=35:EvenRow"
         _StyleDefs(136) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(137) =   "Named:id=36:OddRow"
         _StyleDefs(138) =   ":id=36,.parent=29"
         _StyleDefs(139) =   "Named:id=133:RecordSelector"
         _StyleDefs(140) =   ":id=133,.parent=30"
         _StyleDefs(141) =   "Named:id=136:FilterBar"
         _StyleDefs(142) =   ":id=136,.parent=29"
      End
   End
End
Attribute VB_Name = "frmGas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 51
Option Explicit

Public dDate As Date


Dim rs_Gas As ADODB.Recordset
Dim rs_GasUOM As ADODB.Recordset

Dim DataChanged As Boolean
Private sNAmes As Variant
'Private sNames2 As Variant  'ARS-20120627 ex ARS-20120625 CO2 & H2S
'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
Private lCurrentReport As String
Private bGasDataChanged As Boolean


Private Sub SendCaptionInfo()
Dim sCap As String
Dim i As Integer
Dim fName As String
Dim fPos()
    
    On Error GoTo err_handler
    
    ' Send the current caption information to the Add/Edit screen
     
   fPos = Array(2, 3, 5, 0, 1, 3)
   For i = 0 To 2
      fName = sNAmes(fPos(i))
      Set fld = rs_Gas.fields(fName)
      sCap = frmGasAE.Label1(fPos(i + 3)).Caption
      'frmGasAE.Label1(fPos(i + 3)).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      If i = 0 Or i = 1 Then
         frmGasAE.Label1(fPos(i + 3)).Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, fld.Name))
      Else
         frmGasAE.Label1(fPos(i + 3)).Caption = Replace(sCap, "(x)", "(" & cu.Label(stbl, fld.Name) & ")")
      End If
   Next
  
   Set fld = rs_Gas.fields("MinGas")
   sCap = frmGasAE.Label1(20).Caption
   'frmGasAE.Label1(20).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
       & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
   frmGasAE.Label1(20).Caption = Replace(sCap, "(x)", "(" & cu.Label(stbl, fld.Name) & ")")
  
   Set fld = rs_Gas.fields("MaxGas")
   sCap = frmGasAE.Label1(21).Caption
   'frmGasAE.Label1(21).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
       & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
   frmGasAE.Label1(21).Caption = Replace(sCap, "(x)", "(" & cu.Label(stbl, fld.Name) & ")")
  
  
    sCap = frmGasAE.Frame5.Caption
    'frmGasAE.Frame5.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, "C1") & Mid(sCap, InStr(sCap, "(x") + 2)
   Set fld = rs_Gas.fields("C1")
   frmGasAE.Frame5.Caption = Replace(sCap, "(x)", "(" & cu.Label(stbl, fld.Name) & ")")

exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SendCaptionInfo"
    Resume Next 'exit_sub
  
End Sub


''Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
''Dim Index As Long, savebm As Variant
''Dim fName As String
''Dim X As Variant
''Dim sTmpLabel As String
''
'''Dim lOldPointer As Long
''
''    On Error GoTo err_handler
''
'''    lOldPointer = Screen.MousePointer
'''    Screen.MousePointer = vbHourglass
''
''   If rs_Gas.State <> adStateOpen Then
''      GoTo exit_function
''   End If
''
'''   Figure out which recordset row the bookmark refers to
''    Index = IndexFromBookmark(Bookmark, 0)
''    If Index < abs_Start Or Index >= MaxRow + abs_Start Or _
''       Col < 0 Or Col >= MaxCol Then
''        ' Cell position is invalid, so just return null to
''        ' indicate failure
''        GetUserData = Null
''    Else
''
''        On Error Resume Next
''        savebm = rs_Gas.Bookmark
''        On Error GoTo err_handler
''
''         If rs_Gas.AbsolutePosition <> Index Then
''             rs_Gas.AbsolutePosition = Index
''         End If
''         If rs_GasUOM.AbsolutePosition <> Index Then
''             rs_GasUOM.AbsolutePosition = Index
''         End If
''        fName = sNAmes(Col)
''
''        Select Case Col
''          Case 2, 3
''            If Not IsNull(rs_GasUOM.Fields(fName).Value) Then
''                'GetUserData = Format(cu.getX(stbl, fName, rs_Gas.Fields(fName).Value), "0.0")
''                GetUserData = Format$(rs_GasUOM.Fields(fName).Value, "0.0")
''            Else
''                GetUserData = Null
''            End If
''
''            'Set fld = rs_Gas.Fields(fName)
''            'X = cu.getX(stbl, fld.Name, fld.Value)
''            'GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
''
''          Case 5 To 12
''            If Not IsNull(rs_GasUOM.Fields(fName).Value) Then
''                sTmpLabel = cu.Label(stbl, fName)
''                If sTmpLabel = "%" Or sTmpLabel = "Units" Then
''                    'GetUserData = Format$(cu.getX(stbl, fName, rs_Gas.Fields(fName).Value), "0.00")
''                    GetUserData = Format$(rs_GasUOM.Fields(fName).Value, "0.0000")
''                ElseIf sTmpLabel = "ppm" Then
''                    'GetUserData = Format$(cu.getX(stbl, fName, rs_Gas.Fields(fName).Value), "0")
''                    GetUserData = Format$(rs_GasUOM.Fields(fName).Value, "0")
''                End If
''            Else
''                GetUserData = Null
''            End If
''
''            'Set fld = rs_Gas.Fields(fName)
''            'X = cu.getX(stbl, fld.Name, fld.Value)
''            'If cu.Label(stbl, fld.Name) = "%" Or cu.Label(stbl, fld.Name) = "Units" Then
''            '    GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
''            'ElseIf cu.Label(stbl, fld.Name) = "ppm" Then
''            '    GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
''            'End If
''
''          Case 13 To 19
''            If Not IsNull(rs_Gas.Fields(fName).Value) Then
''                GetUserData = Format$(rs_Gas.Fields(fName).Value, "0.00")
''            Else
''                GetUserData = Null
''            End If
''            'Set fld = rs_Gas.Fields(fName)
''            'X = fld.Value
''            'GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
''          Case Else
''            GetUserData = rs_Gas.Fields(fName).Value
''        End Select
''
''
''    End If
''
''    On Error Resume Next
''    rs_Gas.Bookmark = savebm
''
''exit_function:
'''    Screen.MousePointer = lOldPointer
''    Exit Function
''
''err_handler:
''    LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
''    Resume exit_function
''Resume
''End Function


Private Sub CheckForGas()
    On Error Resume Next
    
    If rs_Gas.RecordCount = 0 Then
        btnEdit.Enabled = False
        btnDelete.Enabled = False
        btnAddPeaks.Enabled = bWriteOK
        btnPickIntervals.Enabled = bWriteOK
    Else
        btnEdit.Enabled = True
        btnAddPeaks.Enabled = bWriteOK
        btnPickIntervals.Enabled = bWriteOK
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
    If (rs_Gas.RecordCount = 0) And _
            (frmGas.Visible) Then
       If bWriteOK Then
        
            ' We'll prompt the user
            If (MsgBox("There are no gases. Add one?", vbYesNo, "No gas") = vbYes) Then
               btnAddNew.Enabled = True
                btnAddNew.SetFocus
                SendKeys "~"
            Else
               btnOK.Enabled = True
               btnOK.SetFocus
               SendKeys "~"
               'Unload Me
            End If
       Else
         MsgBox "There are no gases.", vbOKOnly
         btnOK_Click
       End If
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
    Resume exit_sub
Resume
End Sub


Private Sub btnAddNew_Click()
On Error GoTo err_handler

    Dim lNewSeq As Long
    Dim lNewGasSeq As Long
    Dim i As Integer
    Dim bm As Variant
    Dim fName As String
    Dim x As Variant
    
    ShowStatus ("Adding new gas...")
    
   dbgGas.Enabled = False
   btnAddNew.Enabled = False
   btnEdit.Enabled = False
   btnDelete.Enabled = False
   btnOK.Enabled = False
   btnAddPeaks.Enabled = False
   btnPickIntervals.Enabled = False
   
  ' Create a new gas
    If rs_Gas.RecordCount = 0 Then
        lNewSeq = 1
    Else
      ' Get the next sequence number
        rs_Gas.Sort = "Seq ASC"
        rs_Gas.MoveLast
        lNewSeq = rs_Gas.fields("Seq").value + 1
        rs_Gas.Sort = "Gas_Top_Depth ASC"
    End If
    
'  ' Get Current Report_Number
'    lCurrentReport = frmMorning.lCurrentReport
    
  ' Let the edit screen edit this new gas
    Load frmGasAE
        
    For i = 0 To 18
        frmGasAE.txtGas(i).Text = ""
    Next i
    
'   annotate units labels
    SendCaptionInfo
    
    'xfrmGasAE.cboGasTypes.ListIndex = -1
    frmGasAE.InitialiseAdd
    ShowStatus ("")
    frmGasAE.Show vbModal
    
  ' if OK, save the new gas
    If frmGasAE.Retval = ok Then
        DoEvents
      
      bGasDataChanged = True  'Redraw WellSketch
      
      With rs_Gas
        .AddNew
        ![GAuto] = CreateGUID
        ![GDate] = dDate
        ![Seq] = lNewSeq
        ![MRAuto] = lCurrentReport
      End With
  
  '   Receive the current gas info, already validated
      For i = 0 To 34 '18
        fName = sNAmes(i + 2)
        Select Case i + 2
          Case 2, 3, 5 To 12
            If frmGasAE.txtGas(i).DataChanged Then
            '   convert units of measure
                Set fld = rs_Gas.fields(fName)
                x = frmGasAE.txtGas(i)
                rs_Gas.fields(fName).value = cu.storeY(stbl, fld.Name, x)
                DataChanged = True
            End If
            
          Case 21 To 38
            If frmGasAE.txtGas(i + 1).DataChanged Then
                Set fld = rs_Gas.fields(fName)
                x = frmGasAE.txtGas(i + 1)
                rs_Gas.fields(fName).value = IIf(Len(x) > 0, _
                cu.storeY(stbl, fld.Name, x), Null)
                DataChanged = True
            End If
          
          Case Else
            If frmGasAE.txtGas(i).DataChanged Then
                rs_Gas.fields(fName).value = IIf(Len(frmGasAE.txtGas(i).Text) > 0, _
                frmGasAE.txtGas(i).Text, Null)
                DataChanged = True
            End If
        End Select
      Next i
      
      If frmGasAE.txtGas(36).DataChanged Then
          rs_Gas.fields("Remarks").value = IIf(Len(frmGasAE.txtGas(36).Text) > 0, _
          frmGasAE.txtGas(36).Text, Null)
          DataChanged = True
      End If
      
      
    'ARS-20120627 ex ARS-20120625 CO2 & H2S
'    Dim idx As Integer
'    For i = 0 To UBound(sNames2)
'
'        fName = sNames2(i)
'        idx = i + 37
'
'        Select Case idx
'            Case 37, 38
'                If frmGasAE.txtGas(idx).DataChanged Then
'                    Set fld = rs_Gas.fields(fName)
'                    x = frmGasAE.txtGas(idx)
'                    rs_Gas.fields(fName).value = cu.storeY(stbl, fld.Name, x)
'                    DataChanged = True
'                End If
'
'            Case 39 To 42
'                If frmGasAE.txtGas(idx).DataChanged Then
'                    Set fld = rs_Gas.fields(fName)
'                    x = frmGasAE.txtGas(idx)
'                    rs_Gas.fields(fName).value = IIf(Len(x) > 0, _
'                    cu.storeY(stbl, fld.Name, x), Null)
'                    DataChanged = True
'                End If
'
'        End Select
'
'    Next
'       'end of ARS-20120627 ex ARS-20120625 CO2 & H2S

      rs_Gas.Update
      DoBatchUpdate
      
      DoEvents
      MaxRow = rs_Gas.RecordCount
      
      RefreshGasUOM_Recordset

      dbgGas.ReBind
      DoEvents
      
 '    rs_Gas.Bookmark = rs_Gas.LastModified
      If MaxRow > 0 Then
        rs_Gas.MoveLast
        dbgGas.Bookmark = MakeBookmark(rs_Gas.AbsolutePosition)
      End If
      'btnDelete.Enabled = rs_Gas.RecordCount > 0 And bWriteOK
      
 '    lNewGasSeq = rs_Gas.Fields("GAuto").Value
        
'      'Update Well Sketch
'      Screen.MousePointer = vbHourglass
'      ShowStatus ("Updating Well Sketch...")
'      If IsFormLoaded("frmWellSketch") Then
'         With frmWellSketch
'            .GetGasData
'
'            .DetermineDepthScale
'
'            .DrawSketch .picSketch
'         End With
'      End If
'      Screen.MousePointer = vbDefault
'      ShowStatus ("Ready")
    
    End If
    
    CheckForGas   'Enable Edit/Delete
    Unload frmGasAE
  
exit_sub:
   dbgGas.Enabled = True
   btnAddNew.Enabled = True
   btnAddPeaks.Enabled = True
   btnPickIntervals.Enabled = True
   
   'btnDelete.Enabled = rs_Gas.RecordCount > 0 And bWriteOK
   btnOK.Enabled = True
   
   Set frmGasAE = Nothing

   Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnAddNew_Click"
    Resume exit_sub 'Next exit_sub
      
End Sub


Private Sub btnAddPeaks_Click()
Dim lNewSeq As Long
Dim lNewGasSeq As Long
Dim i As Integer
'Dim lCurrentReport As String
Dim bm As Variant
Dim fName As String
Dim x As Variant
    
On Error GoTo err_handler
    
   ShowStatus ("Adding new gas...")
    
   dbgGas.Enabled = False
   btnAddNew.Enabled = False
   btnEdit.Enabled = False
   btnDelete.Enabled = False
   btnOK.Enabled = False
   btnAddPeaks.Enabled = False
   btnPickIntervals.Enabled = False
   
'  ' Create a new gas
'    If rs_Gas.RecordCount = 0 Then
'        lNewSeq = 1
'    Else
'      ' Get the next sequence number
'        rs_Gas.Sort = "Seq ASC"
'        rs_Gas.MoveLast
'        lNewSeq = rs_Gas.Fields("Seq").Value + 1
'        rs_Gas.Sort = "Gas_Top_Depth ASC"
'    End If
'
  ' Get Current Report_Number
'    lCurrentReport = frmMorning.lCurrentReport
    
  ' Let the edit screen edit this new gas
    Load frmGasAE
        
    For i = 0 To 18
        frmGasAE.txtGas(i).Text = ""
    Next i
    
'   annotate units labels
    SendCaptionInfo
    
    'xfrmGasAE.cboGasTypes.ListIndex = -1
    frmGasAE.InitialiseAdd True
    frmGasAE.sMRAuto = lCurrentReport
    frmGasAE.dDate = dDate
    
    ShowStatus ("")
    frmGasAE.Show vbModal
    
   'if OK, save then refresh data
   If frmGasAE.Retval = ok Then
      DoEvents
      
      bGasDataChanged = True  'Redraw WellSketch
      
'      With rs_Gas
'        .AddNew
'        ![GAuto] = CreateGUID
'        ![GDate] = dDate
'        ![Seq] = lNewSeq
'        ![MRAuto] = lCurrentReport
'      End With
'
'  '   Receive the current gas info, already validated
'      For i = 0 To 18
'        fName = sNAmes(i + 2)
'        Select Case i + 2
'          Case 2, 3, 5 To 12
'            If frmGasAE.txtGas(i).DataChanged Then
'            '   convert units of measure
'                Set fld = rs_Gas.Fields(fName)
'                X = frmGasAE.txtGas(i)
'                rs_Gas.Fields(fName).Value = cu.storeY(stbl, fld.Name, X)
'                DataChanged = True
'            End If
'          Case Else
'            If frmGasAE.txtGas(i).DataChanged Then
'                rs_Gas.Fields(fName).Value = IIf(Len(frmGasAE.txtGas(i).Text) > 0, _
'                frmGasAE.txtGas(i).Text, Null)
'                DataChanged = True
'            End If
'        End Select
'      Next i
'
'      rs_Gas.Update
'      DoBatchUpdate
      
      DoEvents
'      MaxRow = rs_Gas.RecordCount
      
      RefreshGas_Recordset
      RefreshGasUOM_Recordset
      MaxRow = rs_Gas.RecordCount

      dbgGas.ReBind
      DoEvents
      
 '    rs_Gas.Bookmark = rs_Gas.LastModified
      If MaxRow > 0 Then
        rs_Gas.MoveLast
        dbgGas.Bookmark = MakeBookmark(rs_Gas.AbsolutePosition)
      End If
      'btnDelete.Enabled = rs_Gas.RecordCount > 0 And bWriteOK
      
 '    lNewGasSeq = rs_Gas.Fields("GAuto").Value
        
'      'Update Well Sketch
'      Screen.MousePointer = vbHourglass
'      ShowStatus ("Updating Well Sketch...")
'      If IsFormLoaded("frmWellSketch") Then
'         With frmWellSketch
'            .GetGasData
'
'            .DetermineDepthScale
'
'            .DrawSketch .picSketch
'         End With
'      End If
'      Screen.MousePointer = vbDefault
'      ShowStatus ("Ready")
    
   End If
   
   CheckForGas   'Enable Edit/Delete
   Unload frmGasAE

exit_sub:
   dbgGas.Enabled = True
   btnAddNew.Enabled = True
   btnAddPeaks.Enabled = True
   btnPickIntervals.Enabled = True
   
   'btnDelete.Enabled = rs_Gas.RecordCount > 0 And bWriteOK
   btnOK.Enabled = True
   Set frmGasAE = Nothing
   
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnAddPeaks_Click"
   Resume exit_sub 'Next exit_sub
 Resume
End Sub


Private Sub btnEdit_Click()
On Error GoTo err_handler

 '  Dim lSeq As Long
    Dim i As Integer
    Dim fName As String
    Dim bm As Variant
    Dim x As Variant
    
    btnDelete.Enabled = False
    btnEdit.Enabled = False
    btnAddNew.Enabled = False
    btnOK.Enabled = False
    dbgGas.Enabled = False
    btnAddPeaks.Enabled = False
    btnPickIntervals.Enabled = False
    
    ShowStatus ("Loading gas...")
    Load frmGasAE
        
    frmGasAE.bLoadingData = True
    
  ' Send the current gas info
    For i = 0 To 34
        fName = sNAmes(i + 2)
        If i < 19 Then
         frmGasAE.txtGas(i).Text = Field2Text(rs_Gas.fields(fName).value)
        Else
         frmGasAE.txtGas(i + 1).Text = Field2Text(rs_Gas.fields(fName).value)
        End If
        fName = sNAmes(i + 2)
        Select Case i + 2
          Case 2, 3
            'Convert units of measure - depths
            Set fld = rs_Gas.fields(fName)
            x = cu.getX(stbl, fld.Name, fld.value)
            frmGasAE.txtGas(i).Text = Format(x, "0.00")
          
          Case 5 To 12
            'Convert units of measure - gas
            Set fld = rs_Gas.fields(fName)
            x = cu.getX(stbl, fld.Name, fld.value)
            If cu.Label(stbl, fld.Name) = "%" Then
               If i + 2 = 5 Then
                frmGasAE.txtGas(i).Text = Format(x, "0.00")
               Else
                frmGasAE.txtGas(i).Text = Format(x, "0.0000")
               End If
            ElseIf cu.Label(stbl, fld.Name) = "ppm" Then
                frmGasAE.txtGas(i).Text = Format(x, "0")
            Else
                frmGasAE.txtGas(i).Text = Format(x, "0.00")
            End If
          
          Case 21 To 38
            'If IsNull(rs_Gas.Fields(fName).Value) Then
            '   frmGasAE.txtGas(i + 1).Text = ""
            'Else
            '   frmGasAE.txtGas(i + 1).Text = rs_Gas.Fields(fName).Value
            'End If
            'Convert units of measure - gas
            Set fld = rs_Gas.fields(fName)
            x = cu.getX(stbl, fld.Name, fld.value)
            If cu.Label(stbl, fld.Name) = "%" Or (cu.Label(stbl, fld.Name) = "volpercent") Then
                frmGasAE.txtGas(i + 1).Text = Format(x, "0.0000")
            ElseIf cu.Label(stbl, fld.Name) = "ppm" Then
                frmGasAE.txtGas(i + 1).Text = Format(x, "0")
            Else
                frmGasAE.txtGas(i + 1).Text = Format(x, "0.00")
            End If
          
          Case Else
            'rs_Gas.Fields(fName).Value = IIf(Len(frmGasAE.txtGas(i).Text) > 0, _
            frmGasAE.txtGas(i).Text, Null)
            If IsNull(rs_Gas.fields(fName).value) Then
               frmGasAE.txtGas(i).Text = ""
            Else
               frmGasAE.txtGas(i).Text = rs_Gas.fields(fName).value
            End If
        End Select
    Next i
    
    On Error Resume Next
    If Not IsNull(rs_Gas.fields("Remarks").value) Then
      frmGasAE.txtGas(36).Text = rs_Gas.fields("Remarks").value
    Else
      frmGasAE.txtGas(36).Text = ""
    End If
    
    
    
'    'ARS-20120627 ex ARS-20120625   CO2 & H2S
'    Dim idx As Integer
'    For i = 0 To UBound(sNames2)
'
'        fName = sNames2(i)
'        idx = i + 37
'
'        Select Case idx
'            Case 37, 38
'                Set fld = rs_Gas.fields(fName)
'                x = cu.getX(stbl, fld.Name, fld.value)
'                If cu.Label(stbl, fld.Name) = "%" Then
'                    frmGasAE.txtGas(idx).Text = Format(x, "0.0000")
'                ElseIf cu.Label(stbl, fld.Name) = "ppm" Then
'                    frmGasAE.txtGas(idx).Text = Format(x, "0")
'                Else
'                    frmGasAE.txtGas(idx).Text = Format(x, "0.00")
'                End If
'
'
'            Case 39 To 42
'                Set fld = rs_Gas.fields(fName)
'                x = cu.getX(stbl, fld.Name, fld.value)
'                If cu.Label(stbl, fld.Name) = "%" Or (cu.Label(stbl, fld.Name) = "volpercent") Then
'                    frmGasAE.txtGas(idx).Text = Format(x, "0.0000")
'                ElseIf cu.Label(stbl, fld.Name) = "ppm" Then
'                    frmGasAE.txtGas(idx).Text = Format(x, "0")
'                Else
'                    frmGasAE.txtGas(idx).Text = Format(x, "0.00")
'                End If
'
'        End Select
'
'    Next
'    'end of ARS-20120627 ex ARS-20120625   CO2 & H2S
    
    On Error GoTo err_handler


    frmGasAE.bLoadingData = False
    
'   units labels
    SendCaptionInfo
    
  ' lSeq = rs_Gas.Fields("GAuto").Value
    frmGasAE.InitialiseEdit
    ShowStatus ("")
    frmGasAE.Show vbModal
    
    If frmGasAE.Retval = ok Then
        DoEvents
        
    ' rs_Gas.Edit
      DataChanged = False
    ' Receive the current gas info, already validated
      For i = 0 To 34
        fName = sNAmes(i + 2)
        Select Case i + 2
          Case 2, 3, 5 To 12
        '   convert units of measure
            If frmGasAE.txtGas(i).DataChanged Then
                Set fld = rs_Gas.fields(fName)
                x = frmGasAE.txtGas(i)
                rs_Gas.fields(fName).value = cu.storeY(stbl, fld.Name, x)
                DataChanged = True
            End If
          
          Case 21 To 38
            If frmGasAE.txtGas(i + 1).DataChanged Then
                Set fld = rs_Gas.fields(fName)
                x = frmGasAE.txtGas(i + 1)
                rs_Gas.fields(fName).value = IIf(Len(x) > 0, _
                cu.storeY(stbl, fld.Name, x), Null)
                DataChanged = True
            End If
          
          Case Else
            If frmGasAE.txtGas(i).DataChanged Then
                rs_Gas.fields(fName).value = IIf(Len(frmGasAE.txtGas(i).Text) > 0, _
                frmGasAE.txtGas(i).Text, Null)
                DataChanged = True
            End If
        End Select
      Next i
      
      On Error Resume Next
      If frmGasAE.txtGas(36).DataChanged Then
          rs_Gas.fields("Remarks").value = IIf(Len(frmGasAE.txtGas(36).Text) > 0, _
          frmGasAE.txtGas(36).Text, Null)
          DataChanged = True
      End If
      
    'ARS-20120627 ex ARS-20120625 CO2 & H2S
'    For i = 0 To UBound(sNames2)
'
'        fName = sNames2(i)
'        idx = i + 37
'
'        Select Case idx
'            Case 37, 38
'                If frmGasAE.txtGas(idx).DataChanged Then
'                    Set fld = rs_Gas.fields(fName)
'                    x = frmGasAE.txtGas(idx)
'                    rs_Gas.fields(fName).value = cu.storeY(stbl, fld.Name, x)
'                    DataChanged = True
'                End If
'
'            Case 39 To 42
'                If frmGasAE.txtGas(idx).DataChanged Then
'                    Set fld = rs_Gas.fields(fName)
'                    x = frmGasAE.txtGas(idx)
'                    rs_Gas.fields(fName).value = IIf(Len(x) > 0, _
'                    cu.storeY(stbl, fld.Name, x), Null)
'                    DataChanged = True
'                End If
'
'        End Select
'
'    Next
'       'end of ARS-20120627 ex ARS-20120625 CO2 & H2S
        
      On Error GoTo err_handler
      
      If DataChanged Then
         
         bGasDataChanged = True  'Redraw WellSketch
          
          rs_Gas.Update
          DoBatchUpdate
          bm = rs_Gas.Bookmark
          
          RefreshGasUOM_Recordset
          'dbgGas.Rebind
          
          If MaxRow > 0 Then
            rs_Gas.Bookmark = bm
            dbgGas.Bookmark = MakeBookmark(rs_Gas.AbsolutePosition)
            dbgGas.RefetchRow dbgGas.Bookmark
          End If
      
'         'Update Well Sketch
'         Screen.MousePointer = vbHourglass
'         ShowStatus ("Updating Well Sketch...")
'         If IsFormLoaded("frmWellSketch") Then
'            With frmWellSketch
'               .GetGasData
'
'               .DetermineDepthScale
'
'               .DrawSketch .picSketch
'            End With
'         End If
'         Screen.MousePointer = vbDefault
'         ShowStatus ("Ready")
      End If
    End If
    
  CheckForGas
    
    Unload frmGasAE

exit_sub:
    'btnDelete.Enabled = False
    'btnEdit.Enabled = True
    btnAddNew.Enabled = bWriteOK 'True
    btnOK.Enabled = True
    btnPickIntervals.Enabled = bWriteOK 'True
    btnAddPeaks.Enabled = bWriteOK 'True
    dbgGas.Enabled = True
   Set frmGasAE = Nothing
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnEdit_Click"
    Resume exit_sub
      

End Sub


Private Sub btnDelete_Click()
Dim sMsg As String
'Dim i As Integer
Dim bInTrans As Boolean
Dim lErr As Long
Dim sErr As String
Dim rpos As Long

    On Error GoTo err_handler
    
    btnDelete.Enabled = False
    btnEdit.Enabled = False
    btnAddNew.Enabled = False
    btnAddPeaks.Enabled = False
    btnPickIntervals.Enabled = False
    
    btnOK.Enabled = False
    dbgGas.Enabled = False
   
    sMsg = "Delete this Gas?"
    If (MsgBox(sMsg, vbQuestion + vbOKCancel, "Gas Delete") = vbOK) Then
        ' Delete the Gas
        
        RWEB_Open
        Set rs_Gas.ActiveConnection = cnRweb
        rs_Gas.UpdateBatch
        
        cnRweb.BeginTrans
        bInTrans = True
        
         If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
            NavDeleteForeignKey "Gas_Table", "GAuto", 0, False, False
         End If
        
        rpos = rs_Gas.AbsolutePosition
        rs_Gas.Delete
        rs_Gas.UpdateBatch
        
        cnRweb.CommitTrans
        bInTrans = False
        Set rs_Gas.ActiveConnection = Nothing
        RWEB_Close
        
        DataChanged = False
        
        bGasDataChanged = True  'Redraw WellSketch
        
        RefreshGas_Recordset
        
        MaxRow = rs_Gas.RecordCount
        
        RefreshGasUOM_Recordset
        
        dbgGas.ReBind
        'dbgGas.Delete
        
        If MaxRow > 0 Then
          If MaxRow < rpos Then
            rs_Gas.MoveLast
            dbgGas.Bookmark = MakeBookmark(rs_Gas.AbsolutePosition)
          Else
            dbgGas.ApproxCount = MaxRow
          End If
        End If
        
        'CheckForGas
        'HandleEmptyGrid
         
''         'Update Well Sketch
''         Screen.MousePointer = vbHourglass
''         ShowStatus ("Updating Well Sketch...")
''         If IsFormLoaded("frmWellSketch") Then
''            With frmWellSketch
''               .GetGasData
''
''               .DetermineDepthScale
''
''               .DrawSketch .picSketch
''            End With
''         End If
''         Screen.MousePointer = vbDefault
''         ShowStatus ("Ready")
      CheckForGas
    End If
    
exit_sub:
    btnAddNew.Enabled = True
    btnOK.Enabled = True
    
    btnAddPeaks.Enabled = True
    btnPickIntervals.Enabled = True
    
    dbgGas.Enabled = True
    
    
    Exit Sub
    
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    If bInTrans Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    
    LogError lErr, sErr, Me.Name & ".btnDelete_Click"
    Resume exit_sub
      
End Sub

Private Sub btnOK_Click()
  
    DoBatchUpdate
    Unload Me
    
exit_sub:
    Exit Sub
    
End Sub


Private Function DoReportIntervalsExist() As Boolean
Dim rs As ADODB.Recordset
Dim sSQL As String

   On Error GoTo err_handler
   'lCurrentReport
   sSQL = "SELECT COUNT(*) FROM Interval_Table "
   sSQL = sSQL & " WHERE MRAuto=" & SqlChar(lCurrentReport)
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly
   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
         If rs.fields(0).value <> 0 Then
            DoReportIntervalsExist = True
         End If
      End If
   End If
   
exit_function:
   ReleaseObject rs
   RWEB_Close
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DoReportIntervalsExist()"
   Resume exit_function

End Function

Private Sub btnPickIntervals_Click()
Dim bError As Boolean
Dim frmSelect As frmIntervalSelect

   On Error GoTo err_handler
    
   If Not DoReportIntervalsExist Then
      MsgBox "Lithological Intervals have not yet been defined for this Morning Report.", vbInformation + vbOKOnly, "Pick Intervals"
      GoTo exit_sub
   End If
   'DoUpdate
   'lCurrentReport = rs_Morning![MRAuto]
   'dReportNumber = rs_Morning!Report_Number
   
   ShowStatus "Loading Interval data Form..."
   
   Screen.MousePointer = vbHourglass
   
   dbgGas.Enabled = False

   btnAddPeaks.Enabled = False
   btnPickIntervals.Enabled = False
   btnOK.Enabled = False
   btnEdit.Enabled = False
   btnDelete.Enabled = False
   
   
   Set frmSelect = New frmIntervalSelect
   frmSelect.MR_ReportID = lCurrentReport
   frmSelect.MR_Date = dDate
   
   'Load frmIntervalSelect
   'frmSelect.dDate = dDate
   'ShowStatus "Ready"
   'Screen.MousePointer = vbDefault
   frmSelect.Show vbModal
     
''''''''''''''''''''''
   If frmSelect.bResult = True Then
      DoEvents
      
      bGasDataChanged = True  'Redraw WellSketch
      
      DoEvents
      
      RefreshGas_Recordset
      RefreshGasUOM_Recordset
      MaxRow = rs_Gas.RecordCount

      dbgGas.ReBind
      DoEvents
      
 '    rs_Gas.Bookmark = rs_Gas.LastModified
      If MaxRow > 0 Then
        rs_Gas.MoveLast
        dbgGas.Bookmark = MakeBookmark(rs_Gas.AbsolutePosition)
      End If
   End If
   
   CheckForGas   'Enable Edit/Delete

''''''''''''''''''''''

exit_sub:
   ShowStatus "Ready"
   Screen.MousePointer = vbDefault
   ReleaseObject frmSelect
   dbgGas.Enabled = True
   
   btnAddNew.Enabled = True
   btnAddPeaks.Enabled = True
   btnPickIntervals.Enabled = True
   btnOK.Enabled = True
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnPickIntervals_Click"
   Resume exit_sub
End Sub


Private Sub dbgGas_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  rpos = IndexFromBookmark(dbgGas.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_Gas.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgGas_RowColChange"
  Resume exit_sub
  
End Sub


Private Sub dbgGas_SelChange(Cancel As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  rpos = IndexFromBookmark(dbgGas.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_Gas.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgGas_SelChange"
  Resume exit_sub
  
End Sub


Private Sub dbgGas_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    
Dim ColIndex As Integer, j As Integer
Dim RowsFetched As Integer, i As Long
Dim NewPosition As Long, Bookmark As Variant
Dim lOldMousePtr As Long
Dim BuffData As Variant

   On Error GoTo err_handler

   lOldMousePtr = Screen.MousePointer
   Screen.MousePointer = vbHourglass
   
   RowsFetched = 0
    
   For i = 0 To RowBuf.RowCount - 1
      ' Get the bookmark of the next available row
      Bookmark = GetRelativeBookmark(StartLocation, OffSet + i)
    
      ' If the next row is BOF or EOF, then stop fetching
      ' and return any rows fetched up to this point.
      If IsNull(Bookmark) Then Exit For
    
      ' Place the record data into the row buffer

Dim index As Long, savebm As Variant
Dim fName As String
Dim x As Variant
Dim sTmpLabel As String

      On Error Resume Next
      savebm = rs_Gas.Bookmark
      On Error GoTo err_handler

      If rs_Gas.State = adStateOpen Then

         index = IndexFromBookmark(Bookmark, 0)
         
         If index < abs_Start Or index >= MaxRow + abs_Start Then
         Else
            If rs_Gas.AbsolutePosition <> index Then
                rs_Gas.AbsolutePosition = index
            End If
            If rs_GasUOM.AbsolutePosition <> index Then
                rs_GasUOM.AbsolutePosition = index
            End If
         End If
            
         For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
               
            'RowBuf.Value(i, j) = GetUserData(Bookmark, ColIndex)
            'Formally GetUserData
            '==========================
            If index < abs_Start Or index >= MaxRow + abs_Start Or ColIndex < 0 Or ColIndex >= MaxCol Then
               BuffData = Null
            Else
            
               
               fName = sNAmes(ColIndex)
               
               Select Case ColIndex
                 Case 2, 3
                   If Not IsNull(rs_GasUOM.fields(fName).value) Then
                       'GetUserData = Format(cu.getX(stbl, fName, rs_Gas.Fields(fName).Value), "0.0")
                       BuffData = Format$(rs_GasUOM.fields(fName).value, "0.0")
                   Else
                       BuffData = Null
                   End If
                   
                   'Set fld = rs_Gas.Fields(fName)
                   'X = cu.getX(stbl, fld.Name, fld.Value)
                   'GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
                 
                 Case 5 To 12
                   If Not IsNull(rs_GasUOM.fields(fName).value) Then
                       sTmpLabel = cu.Label(stbl, fName)
                       If sTmpLabel = "%" Or sTmpLabel = "Units" Then
                           'GetUserData = Format$(cu.getX(stbl, fName, rs_Gas.Fields(fName).Value), "0.00")
                           If ColIndex = 5 Then
                              BuffData = Format$(rs_GasUOM.fields(fName).value, "0.00")
                           Else
                              BuffData = Format$(rs_GasUOM.fields(fName).value, "0.0000")
                           End If
                       ElseIf sTmpLabel = "ppm" Then
                           'GetUserData = Format$(cu.getX(stbl, fName, rs_Gas.Fields(fName).Value), "0")
                           BuffData = Format$(rs_GasUOM.fields(fName).value, "0")
                       End If
                   Else
                       BuffData = Null
                   End If
                 
                   'Set fld = rs_Gas.Fields(fName)
                   'X = cu.getX(stbl, fld.Name, fld.Value)
                   'If cu.Label(stbl, fld.Name) = "%" Or cu.Label(stbl, fld.Name) = "Units" Then
                   '    GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
                   'ElseIf cu.Label(stbl, fld.Name) = "ppm" Then
                   '    GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
                   'End If
                 
                 Case 13 To 19
                   If Not IsNull(rs_Gas.fields(fName).value) Then
                       BuffData = Format$(rs_Gas.fields(fName).value, "0.00")
                   Else
                       BuffData = Null
                   End If
                   'Set fld = rs_Gas.Fields(fName)
                   'X = fld.Value
                   'GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
                 
'                 Case 22, 23    'ARS-20120627 ex ARS-20120625 CO2 & H2S
'                    Dim fName2 As String
'                    If ColIndex = 22 Then fName2 = "CO2" Else fName2 = "H2S"
'
'                    If Not IsNull(rs_GasUOM.fields(fName2).value) Then
'                       sTmpLabel = cu.Label(stbl, fName2)
'                       If sTmpLabel = "%" Or sTmpLabel = "Units" Then
'                            BuffData = Format$(rs_GasUOM.fields(fName2).value, "0.0000")
'                       ElseIf sTmpLabel = "ppm" Then
'                           'GetUserData = Format$(cu.getX(stbl, fName, rs_Gas.Fields(fName).Value), "0")
'                           BuffData = Format$(rs_GasUOM.fields(fName2).value, "0")
'                       End If
'                   Else
'                       BuffData = Null
'                   End If
                 
                 Case Else
                     If ColIndex = 21 Then
                        If Not IsNull(rs_Gas.fields("Remarks").value) Then
                           BuffData = rs_Gas.fields("Remarks").value
                        Else
                           BuffData = Null
                        End If
                     Else
                 'Debug.Print ColIndex
                        BuffData = rs_Gas.fields(fName).value
                     End If
               End Select
            End If
            '==========================
            
            RowBuf.value(i, j) = BuffData
            
         Next j
      End If
    
      On Error Resume Next
      rs_Gas.Bookmark = savebm
    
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
   dbgGas.ApproxCount = MaxRow

exit_sub:
   Screen.MousePointer = lOldMousePtr
   Exit Sub
  
err_handler:
   If Err.Number <> -2147217885 And (Err.Number <> 3021) Then
      LogError Err.Number, Err.Description, Me.Name & ".dbgGas_UnboundReadDataEx"
   End If
   Resume exit_sub
Resume
End Sub

Private Sub Form_Activate()
Static bBeenHere As Boolean
    
    If Not bBeenHere Then
        bBeenHere = True
        'HandleEmptyGrid
    End If
    
End Sub


Private Sub Form_Load()
Dim i As Integer
Dim sSQL As String
'Dim lCurrentReport As String
Dim sCap As String
    
   bGasDataChanged = False
   'dbgGas.dr
   On Error GoTo err_handler
   
   FontFormControls Me
  
' set units conversion object
  Set cu = frmMorningDate.cu
  stbl = "Gas_Table"

  ' Get Current Report_Number
  lCurrentReport = frmMorning.lCurrentReport
  
' Datasource Initialisation
  DataChanged = False
    
   'ARS-20120627 ex  ARS-20120627, add CO2 & H2S fields in query
   sSQL = "SELECT GAuto, MRAuto, [GDate], Seq, Gas_Top_Depth, Gas_Bottom_Depth, " _
      & " Gas_Type, Total_Gas, C1, C2, C3, iC4, nC4, iC5, nC5, Ratio_C1_Total, " _
      & " Ratio_C2_Total, Ratio_C3_Total, Ratio_iC4nC4_Total, Ratio_iC5nC5_Total, " _
      & " Wh, Bh, Ch, MinGas, MaxGas, MinC1, MaxC1, MinC2, MaxC2, MinC3, MaxC3, " _
      & " Min_iC4, Max_iC4, Min_nC4, Max_nC4, Min_iC5, Max_iC5, Min_nC5, Max_nC5, Remarks " _
      & " FROM  Gas_Table " _
      & " WHERE Gas_Table.MRAuto = " & SqlChar(lCurrentReport) _
      & " ORDER BY Gas_Top_Depth "
    
      '& " CO2, H2S, MinCO2, MaxCO2, MinH2S, MaxH2S " _

   Set rs_Gas = New ADODB.Recordset
   rs_Gas.CursorLocation = adUseClient
   RWEB_Open
   rs_Gas.open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   rs_Gas.Properties("Update Criteria") = adCriteriaKey
   Set rs_Gas.ActiveConnection = Nothing
   rs_Gas("Gas_Top_Depth").Properties("Optimize") = True
   rs_Gas("Seq").Properties("Optimize") = True
   
   
   
   RWEB_Close
  
   'index of field names for grid and edit form
   sNAmes = Array("GDate", "Seq", "Gas_Top_Depth", _
      "Gas_Bottom_Depth", "Gas_Type", "Total_Gas", "C1", "C2", "C3", "iC4", _
      "nC4", "iC5", "nC5", "Ratio_C1_Total", "Ratio_C2_Total", _
      "Ratio_C3_Total", "Ratio_iC4nC4_Total", "Ratio_iC5nC5_Total", _
      "Wh", "Bh", "Ch", _
      "MinGas", "MaxGas", "MinC1", "MaxC1", "MinC2", "MaxC2", "MinC3", "MaxC3", _
      "Min_iC4", "Max_iC4", "Min_nC4", "Max_nC4", "Min_iC5", "Max_iC5", "Min_nC5", "Max_nC5")
      
'    sNames2 = Array("CO2", "H2S", "MinCO2", "MaxCO2", "MinH2S", "MaxH2S")
'
' set units-labels on grid-column headings
'
  MaxCol = 22 '21 '6 '21
  'MaxCol = 24 '21 '6 '21    'ARS-20120627 ex ARS-20120625 change 22 to 24
  
   Do While dbgGas.Columns.Count > MaxCol
      dbgGas.Columns.Remove (dbgGas.Columns.Count - 1)
   Loop
  
'   dbgGas.Columns(2).Width = (dbgGas.Width - dbgGas.Columns(2).Left) / 4 - (Screen.TwipsPerPixelX)
'   dbgGas.Columns(3).Width = dbgGas.Columns(2).Width
'   dbgGas.Columns(4).Width = dbgGas.Columns(2).Width
  
  For i = 1 To MaxCol
    If i <= 22 Then
        Set fld = rs_Gas.fields(sNAmes(i - 1))
'    Else
'        Set fld = rs_Gas.fields(sNames2(i - 23))    'ARS-20120627 ex ARS-20120625 CO2 & H2S
    End If
    sCap = dbgGas.Columns(i - 1).Caption
    If InStr(sCap, "(x)") > 0 Then
'      dbgGas.Columns(i - 1).Caption = Mid(sCap, 1, InStr(sCap, _
'        "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      dbgGas.Columns(i - 1).Caption = Replace(sCap, "(x)", "(" & cu.Label(stbl, fld.Name) & ")")
    End If
  Next
    
    '
    ' setup grid
    MaxRow = rs_Gas.RecordCount
   
    RefreshGasUOM_Recordset
    
    dbgGas.ReBind
    If MaxRow > 0 Then
        rs_Gas.MoveLast
        dbgGas.Bookmark = MakeBookmark(rs_Gas.AbsolutePosition)
    End If
    
    btnAddNew.Enabled = bWriteOK
    btnEdit.Enabled = (rs_Gas.RecordCount > 0) And bWriteOK
    btnDelete.Enabled = (rs_Gas.RecordCount > 0) And bWriteOK
    btnAddPeaks.Enabled = bWriteOK '(rs_Gas.RecordCount > 0) And bWriteOK
    btnPickIntervals.Enabled = bWriteOK '(rs_Gas.RecordCount > 0) And bWriteOK
    
   If Not bWriteOK Then
      btnEdit.Caption = "&View..."
   End If

   CheckForGas


exit_sub:
    If Not (rs_Gas Is Nothing) Then
        Set rs_Gas.ActiveConnection = Nothing
    End If
    RWEB_Close
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume exit_sub
  

End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  If Not rs_Gas Is Nothing Then
    rs_Gas.Close
    Set rs_Gas = Nothing
  End If
  'db.Close
  'Set db = Nothing
  
   'Update Well Sketch
   If bGasDataChanged = True Then
    
      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .GetGasData
            
            .DetermineDepthScale
            
            .DrawSketch .picSketch
         End With
      End If
      Screen.MousePointer = vbDefault
      ShowStatus ("Ready")
   End If
   
End Sub


Private Sub DoBatchUpdate()

    On Error GoTo err_handler
    
    If DataChanged Then
        RWEB_Open
        Set rs_Gas.ActiveConnection = cnRweb
        rs_Gas.UpdateBatch
        Set rs_Gas.ActiveConnection = Nothing
        DataChanged = False
        RWEB_Close
    End If
    
exit_sub:
    Exit Sub
    
err_handler:

    Resume exit_sub
End Sub


Sub RefreshGas_Recordset()
Dim sSQL As String

   sSQL = "SELECT GAuto, MRAuto, [GDate], Seq, Gas_Top_Depth, Gas_Bottom_Depth, " _
      & " Gas_Type, Total_Gas, C1, C2, C3, iC4, nC4, iC5, nC5, Ratio_C1_Total, " _
      & " Ratio_C2_Total, Ratio_C3_Total, Ratio_iC4nC4_Total, Ratio_iC5nC5_Total, " _
      & " Wh, Bh, Ch, MinGas, MaxGas, MinC1, MaxC1, MinC2, MaxC2, MinC3, MaxC3, " _
      & " Min_iC4, Max_iC4, Min_nC4, Max_nC4, Min_iC5, Max_iC5, Min_nC5, Max_nC5, Remarks, CO2, H2S,  " _
      & " MinCO2, MaxCO2, MinH2S, MaxH2S " _
      & " FROM  Gas_Table " _
      & " WHERE Gas_Table.MRAuto = " & SqlChar(lCurrentReport) _
      & " ORDER BY Gas_Top_Depth "
    
   ReleaseObject rs_Gas
   
   Set rs_Gas = New ADODB.Recordset
   rs_Gas.CursorLocation = adUseClient
   RWEB_Open
   rs_Gas.open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   rs_Gas.Properties("Update Criteria") = adCriteriaKey
   Set rs_Gas.ActiveConnection = Nothing
   rs_Gas("Gas_Top_Depth").Properties("Optimize") = True
   rs_Gas("Seq").Properties("Optimize") = True
   
exit_sub:
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".RefreshGas_Recordset"
   Resume exit_sub
 Resume
End Sub


Sub RefreshGasUOM_Recordset()
Dim sSQL As String

   On Error GoTo err_handler
   
   'sSQL = rs_Gas.Source
   sSQL = "SELECT  Gas_Top_Depth, Gas_Bottom_Depth,"
   'sSQL = sSQL & " Gas_Type, Total_Gas, C1, C2, C3, iC4, nC4, iC5, nC5, Remarks "
   sSQL = sSQL & " Gas_Type, Total_Gas, C1, C2, C3, iC4, nC4, iC5, nC5, Remarks "
   sSQL = sSQL & " FROM  Gas_Table "
   sSQL = sSQL & " WHERE Gas_Table.MRAuto = " & SqlChar(frmMorning.lCurrentReport)
   sSQL = sSQL & " ORDER BY Gas_Top_Depth "
   
   Set rs_GasUOM = New ADODB.Recordset
   RWEB_Open
   rs_GasUOM.CursorLocation = adUseClient
   rs_GasUOM.open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   rs_GasUOM.Properties("Update Criteria") = adCriteriaKey
   Set rs_GasUOM.ActiveConnection = Nothing
   RWEB_Close
   
   If rs_GasUOM.State = adStateOpen Then
      If rs_GasUOM.EOF = False Or rs_GasUOM.BOF = False Then
         With rs_GasUOM
            .MoveFirst
            Do While Not .EOF
               .fields("Gas_Top_Depth").value = cu.getX(stbl, "Gas_Top_Depth", .fields("Gas_Top_Depth").value)
               .MoveNext
            Loop
         
            .MoveFirst
            Do While Not .EOF
               .fields("Gas_Bottom_Depth").value = cu.getX(stbl, "Gas_Bottom_Depth", .fields("Gas_Bottom_Depth").value)
               .MoveNext
            Loop
         
            .MoveFirst
            Do While Not .EOF
               .fields("Total_Gas").value = cu.getX(stbl, "Total_Gas", .fields("Total_Gas").value)
               .MoveNext
            Loop
            
            'C1
            .MoveFirst
            Do While Not .EOF
               .fields("C1").value = cu.getX(stbl, "C1", .fields("C1").value)
               .MoveNext
            Loop
            'C2
            .MoveFirst
            Do While Not .EOF
               .fields("C2").value = cu.getX(stbl, "C2", .fields("C2").value)
               .MoveNext
            Loop
            'C3
            .MoveFirst
            Do While Not .EOF
               .fields("C3").value = cu.getX(stbl, "C3", .fields("C3").value)
               .MoveNext
            Loop
            'iC4
            .MoveFirst
            Do While Not .EOF
               .fields("iC4").value = cu.getX(stbl, "iC4", .fields("iC4").value)
               .MoveNext
            Loop
            'nC4
            .MoveFirst
            Do While Not .EOF
               .fields("nC4").value = cu.getX(stbl, "nC4", .fields("nC4").value)
               .MoveNext
            Loop
            'iC5
            .MoveFirst
            Do While Not .EOF
               .fields("iC5").value = cu.getX(stbl, "iC5", .fields("iC5").value)
               .MoveNext
            Loop
            'nC5
            .MoveFirst
            Do While Not .EOF
               .fields("nC5").value = cu.getX(stbl, "nC5", .fields("nC5").value)
               .MoveNext
            Loop
            
'            'ARS-20120627 ex ARS-20120625 CO2 & H2S
'            'CO2
'            .MoveFirst
'            Do While Not .EOF
'               .fields("CO2").value = cu.getX(stbl, "CO2", .fields("CO2").value)
'               .MoveNext
'            Loop
'            'H2S
'            .MoveFirst
'            Do While Not .EOF
'               .fields("H2S").value = cu.getX(stbl, "H2S", .fields("H2S").value)
'               .MoveNext
'            Loop
'            'end of ARS-20120627 ex ARS-20120625 CO2 & H2S
         End With
      End If
   End If

exit_sub:
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".RefreshGasUOM_Recordset"
   Resume exit_sub
   
End Sub
