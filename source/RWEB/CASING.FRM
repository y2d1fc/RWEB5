VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmCasing 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "View Casing Record"
   ClientHeight    =   5835
   ClientLeft      =   1545
   ClientTop       =   2415
   ClientWidth     =   13905
   ControlBox      =   0   'False
   HelpContextID   =   43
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
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   6630
      MaskColor       =   &H00FF00FF&
      Picture         =   "CASING.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   2265
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   8130
      MaskColor       =   &H00FF00FF&
      Picture         =   "CASING.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   2280
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   7620
      MaskColor       =   &H00FF00FF&
      Picture         =   "CASING.frx":03B7
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   2280
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   7110
      MaskColor       =   &H00FF00FF&
      Picture         =   "CASING.frx":08A9
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2280
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.Frame Frame1 
      Caption         =   "Casing/Hole Record"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   9735
      Begin TrueDBGrid80.TDBGrid dbgCasing 
         Height          =   1695
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   9495
         _ExtentX        =   16748
         _ExtentY        =   2990
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Casing String"
         Columns(0).DataField=   "String"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Shoe Depth (x MDRT)"
         Columns(1).DataField=   "Shoe"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Shoe Depth (x TVDRT)"
         Columns(2).DataField=   "Shoe Depth TVDRT"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Hole Depth (x MDRT)"
         Columns(3).DataField=   "Hole Depth"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   " Hole  Size  (x)"
         Columns(4).DataField=   "Hole Size"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Casing       OD       (x)   "
         Columns(5).DataField=   "Casing OD"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   " Casing         ID      (x) "
         Columns(6).DataField=   "Casing ID"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Casing Grade"
         Columns(7).DataField=   "Casing Grade"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Casing Thread"
         Columns(8).DataField=   "Casing Thread"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Hole"
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Hole Depth (x TVDRT)"
         Columns(10).DataField=   ""
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).DataField=   ""
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).DataField=   ""
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   13
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0).AllowColSelect=   0   'False
         Splits(0).FetchRowStyle=   -1  'True
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=13"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8192"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=4"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1720"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1640"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8193"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=5"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=1720"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1640"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8193"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=6"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=1614"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=1535"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=8193"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=7"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=1085"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=1005"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=8193"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=9"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=1270"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=1191"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=8193"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=10"
         Splits(0)._ColumnProps(37)=   "Column(6).Width=1429"
         Splits(0)._ColumnProps(38)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(6)._WidthInPix=1349"
         Splits(0)._ColumnProps(40)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(41)=   "Column(6)._ColStyle=8193"
         Splits(0)._ColumnProps(42)=   "Column(6).Order=11"
         Splits(0)._ColumnProps(43)=   "Column(7).Width=2090"
         Splits(0)._ColumnProps(44)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(7)._WidthInPix=2011"
         Splits(0)._ColumnProps(46)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(7)._ColStyle=8192"
         Splits(0)._ColumnProps(48)=   "Column(7).Order=12"
         Splits(0)._ColumnProps(49)=   "Column(8).Width=1826"
         Splits(0)._ColumnProps(50)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(51)=   "Column(8)._WidthInPix=1746"
         Splits(0)._ColumnProps(52)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(53)=   "Column(8)._ColStyle=8192"
         Splits(0)._ColumnProps(54)=   "Column(8).Order=13"
         Splits(0)._ColumnProps(55)=   "Column(9).Width=1058"
         Splits(0)._ColumnProps(56)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(57)=   "Column(9)._WidthInPix=979"
         Splits(0)._ColumnProps(58)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(59)=   "Column(9)._ColStyle=8193"
         Splits(0)._ColumnProps(60)=   "Column(9).Order=3"
         Splits(0)._ColumnProps(61)=   "Column(10).Width=1614"
         Splits(0)._ColumnProps(62)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(63)=   "Column(10)._WidthInPix=1535"
         Splits(0)._ColumnProps(64)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(65)=   "Column(10)._ColStyle=1"
         Splits(0)._ColumnProps(66)=   "Column(10).Order=8"
         Splits(0)._ColumnProps(67)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(68)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(69)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(70)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(71)=   "Column(11).AllowSizing=0"
         Splits(0)._ColumnProps(72)=   "Column(11).FetchStyle=1"
         Splits(0)._ColumnProps(73)=   "Column(11).Order=1"
         Splits(0)._ColumnProps(74)=   "Column(12).Width=2725"
         Splits(0)._ColumnProps(75)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(76)=   "Column(12)._WidthInPix=2646"
         Splits(0)._ColumnProps(77)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(78)=   "Column(12).AllowSizing=0"
         Splits(0)._ColumnProps(79)=   "Column(12)._ColStyle=8196"
         Splits(0)._ColumnProps(80)=   "Column(12).FetchStyle=1"
         Splits(0)._ColumnProps(81)=   "Column(12).Order=2"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=101,.parent=2,.namedParent=103"
         _StyleDefs(21)  =   "FilterBarStyle:id=104,.parent=1,.namedParent=106"
         _StyleDefs(22)  =   "Splits(0).Style:id=37,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=46,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=38,.parent=2,.locked=-1"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=39,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=40,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=42,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=41,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=43,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=44,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=45,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=102,.parent=101"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=105,.parent=104"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=50,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=47,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=48,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=49,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=54,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=53,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=58,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=62,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=66,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=63,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=64,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=65,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=70,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=38,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=41"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=74,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=71,.parent=38,.alignment=3"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=72,.parent=39,.alignment=3"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=73,.parent=41"
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=78,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=75,.parent=38,.alignment=3"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=76,.parent=39,.alignment=3"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=77,.parent=41"
         _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=82,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=79,.parent=38,.alignment=3"
         _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=80,.parent=39,.alignment=3"
         _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=81,.parent=41"
         _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=86,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=83,.parent=38,.alignment=3"
         _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=84,.parent=39,.alignment=3"
         _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=85,.parent=41"
         _StyleDefs(74)  =   "Splits(0).Columns(10).Style:id=90,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(75)  =   "Splits(0).Columns(10).HeadingStyle:id=87,.parent=38,.alignment=3"
         _StyleDefs(76)  =   "Splits(0).Columns(10).FooterStyle:id=88,.parent=39,.alignment=3"
         _StyleDefs(77)  =   "Splits(0).Columns(10).EditorStyle:id=89,.parent=41"
         _StyleDefs(78)  =   "Splits(0).Columns(11).Style:id=95,.parent=37"
         _StyleDefs(79)  =   "Splits(0).Columns(11).HeadingStyle:id=92,.parent=38"
         _StyleDefs(80)  =   "Splits(0).Columns(11).FooterStyle:id=93,.parent=39"
         _StyleDefs(81)  =   "Splits(0).Columns(11).EditorStyle:id=94,.parent=41"
         _StyleDefs(82)  =   "Splits(0).Columns(12).Style:id=99,.parent=37,.alignment=3,.locked=-1"
         _StyleDefs(83)  =   "Splits(0).Columns(12).HeadingStyle:id=96,.parent=38,.alignment=3"
         _StyleDefs(84)  =   "Splits(0).Columns(12).FooterStyle:id=97,.parent=39,.alignment=3"
         _StyleDefs(85)  =   "Splits(0).Columns(12).EditorStyle:id=98,.parent=41"
         _StyleDefs(86)  =   "Named:id=29:Normal"
         _StyleDefs(87)  =   ":id=29,.parent=0"
         _StyleDefs(88)  =   "Named:id=30:Heading"
         _StyleDefs(89)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(90)  =   ":id=30,.wraptext=-1"
         _StyleDefs(91)  =   "Named:id=31:Footing"
         _StyleDefs(92)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(93)  =   "Named:id=32:Selected"
         _StyleDefs(94)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(95)  =   "Named:id=33:Caption"
         _StyleDefs(96)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(97)  =   "Named:id=34:HighlightRow"
         _StyleDefs(98)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(99)  =   "Named:id=35:EvenRow"
         _StyleDefs(100) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(101) =   "Named:id=36:OddRow"
         _StyleDefs(102) =   ":id=36,.parent=29"
         _StyleDefs(103) =   "Named:id=91:Lesson"
         _StyleDefs(104) =   ":id=91,.parent=29,.locked=-1,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(105) =   "Named:id=100:Document"
         _StyleDefs(106) =   ":id=100,.parent=91,.fgbmp=2"
         _StyleDefs(107) =   "Named:id=103:RecordSelector"
         _StyleDefs(108) =   ":id=103,.parent=30"
         _StyleDefs(109) =   "Named:id=106:FilterBar"
         _StyleDefs(110) =   ":id=106,.parent=29"
         _StyleDefs(111) =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
         _StyleDefs(112) =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
         _StyleDefs(113) =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
         _StyleDefs(114) =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
         _StyleDefs(115) =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
         _StyleDefs(116) =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
         _StyleDefs(117) =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
         _StyleDefs(118) =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
         _StyleDefs(119) =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
         _StyleDefs(120) =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
         _StyleDefs(121) =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
         _StyleDefs(122) =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
         _StyleDefs(123) =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
         _StyleDefs(124) =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
         _StyleDefs(125) =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
         _StyleDefs(126) =   "bmp(0):id=2,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(127) =   "bmp(1):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(128) =   "bmp(2):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(129) =   "bmp(3):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
         _StyleDefs(130) =   "bmp(4):id=2,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAISEhAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(131) =   "bmp(5):id=2,//8A//8A//8A/wAAAAAA/8bGxgAAAISEhMbGxsbGxgAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
         _StyleDefs(132) =   "bmp(6):id=2,AAAA/8bGxgAAAAAAAAAAAISEhISEhMbGxv8A//8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA"
         _StyleDefs(133) =   "bmp(7):id=2,/wAA/wAA/wAAAAAAAISEhP8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA/wAA/wAA/wAA/wAA"
         _StyleDefs(134) =   "bmp(8):id=2,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMbGxgAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
         _StyleDefs(135) =   "bmp(9):id=2,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
         _StyleDefs(136) =   "bmp(10):id=2,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(137) =   "bmp(11):id=2,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(138) =   "bmp(12):id=2,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(139) =   "bmp(13):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(140) =   "bmp(14):id=2,//8A//8A//8A/w=="
      End
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   2640
      TabIndex        =   3
      Top             =   2280
      Width           =   1095
   End
   Begin VB.CommandButton btnEditCasing 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1440
      TabIndex        =   2
      Top             =   2280
      Width           =   1095
   End
   Begin VB.CommandButton btnAddCasing 
      Caption         =   "&Add..."
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   2280
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   8640
      TabIndex        =   0
      Top             =   2280
      Width           =   1095
   End
End
Attribute VB_Name = "frmCasing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 43
Option Explicit


Public sBitSize As String
Private rs_Casing As ADODB.Recordset
Private rs_clone As ADODB.Recordset
Private ThisModule As String
Private DataChanged As Boolean
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field

'20151008 Erwin
'Add by Erwin, 8 Oktober 2015, show CasingID,CasingOD,HoleSize in fraction

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    Dim index As Long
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
        
        rs_Casing.AbsolutePosition = index
    
        Select Case Col
            Case 0
              GetUserData = rs_Casing.Fields("String").value
            Case 1
              Set fld = rs_Casing.Fields("Shoe")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 2
              Set fld = rs_Casing.Fields("Shoe_Depth_TVDRT")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 3
              Set fld = rs_Casing.Fields("Hole_Depth")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 4
              Set fld = rs_Casing.Fields("Hole_Size")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, _
                IIf(cu.Label = "mm", Format(X, "0"), Format(X, "0.000")))
            Case 5
              Set fld = rs_Casing.Fields("Casing_OD")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, _
                IIf(cu.Label = "mm", Format(X, "0"), Format(X, "0.000")))
            Case 6
              Set fld = rs_Casing.Fields("Casing_ID")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, _
                IIf(cu.Label = "mm", Format(X, "0"), Format(X, "0.000")))
            Case 7
              GetUserData = rs_Casing.Fields("Casing_Grade").value
            Case 8
              GetUserData = rs_Casing.Fields("Casing_Thread").value
            Case 9
              GetUserData = GetHoleType(rs_Casing.Fields("HoleId").value)
            Case 10
              Set fld = rs_Casing.Fields("Hole_Depth_TVDRT")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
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
      ThisModule = Me.Name & ".GetUserData"
      LogError Err.Number, Err.Description, ThisModule
   End If
   Resume exit_function
  
End Function

Private Sub HandleEmptyGrid()
    
    On Error GoTo err_handler
    
    ' Handles the "empty grid = show add/edit form"
    '     design philosophy
    ' Force an addnew if no records present
      
    ' Only called if the form is on the screen
    ' (ie. not if called in initialisation)
    If (rs_Casing.RecordCount = 0) And _
            (frmCasing.Visible) Then
        If bWriteOK And modMain.blnWriteWellMaint Then
          ' We'll prompt the user
            If (MsgBox("There is no casing. Add casing?", vbYesNo, "No casing") = vbYes) Then
                btnAddCasing.SetFocus
                SendKeys "~"
            Else
                btnOK.SetFocus
                SendKeys "~"
            End If
        Else
          MsgBox "There is no casing.", vbOKOnly
          btnOK_Click
        End If
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".HandleEmptyGrid"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    
End Sub

Private Sub ReceiveCasingInfo()
  On Error GoTo err_handler

' Receive the current casing information from the Add/Edit screen
    
  DataChanged = False
  With frmCasingAddEdit
    If .txtString.DataChanged Then
      rs_Casing.Fields("String").value = .sString
      DataChanged = True
    End If
    
    If .txtShoe.DataChanged Then
      Set fld = rs_Casing.Fields("Shoe")
      rs_Casing.Fields("Shoe").value = cu.storeY(stbl, fld.Name, .fShoe)
      DataChanged = True
    End If
     
    If .txtShoeTVDRT.DataChanged Then
      Set fld = rs_Casing.Fields("Shoe_Depth_TVDRT")
      rs_Casing.Fields("Shoe_Depth_TVDRT").value = cu.storeY(stbl, fld.Name, .fShoeTVDRT)
      DataChanged = True
    End If
    
    If .txtWeight.DataChanged Then
      Set fld = rs_Casing.Fields("Weight")
      rs_Casing.Fields("Weight").value = cu.storeY(stbl, fld.Name, .fWeight)
      DataChanged = True
    End If
    
    If .txtCasingID.DataChanged Then
      Set fld = rs_Casing.Fields("Casing_ID")
      rs_Casing.Fields("Casing_ID").value = cu.storeY(stbl, fld.Name, .fCasingID)
      DataChanged = True
    End If
    
    If .txtCasingOD.DataChanged Then
      Set fld = rs_Casing.Fields("Casing_OD")
      rs_Casing.Fields("Casing_OD").value = cu.storeY(stbl, fld.Name, .fCasingOD)
      DataChanged = True
    End If
    
    If .txtHoleSize.DataChanged Then
      Set fld = rs_Casing.Fields("Hole_Size")
      rs_Casing.Fields("Hole_Size").value = cu.storeY(stbl, fld.Name, .fHoleSize)
      DataChanged = True
    End If
    
    If .txtHoleDepth.DataChanged Then
      Set fld = rs_Casing.Fields("Hole_Depth")
      rs_Casing.Fields("Hole_Depth").value = cu.storeY(stbl, fld.Name, .fHoleDepth)
      DataChanged = True
    End If
    
    If .txtHoleDepthTVDRT.DataChanged Then
      Set fld = rs_Casing.Fields("Hole_Depth_TVDRT")
      rs_Casing.Fields("Hole_Depth_TVDRT").value = cu.storeY(stbl, fld.Name, .fHoleDepthTVDRT)
      DataChanged = True
    End If
    
    If .txtCasingGrade.DataChanged Then
      rs_Casing.Fields("Casing_Grade").value = .sCasingGrade
      DataChanged = True
    End If
    
    If .txtCasingThread.DataChanged Then
      rs_Casing.Fields("Casing_Thread").value = .sCasingThread
      DataChanged = True
    End If
    
    If .txtCasingComments.DataChanged Then
      rs_Casing.Fields("Casing_Comments").value = .sCasingComments
      DataChanged = True
    End If
    
    If .txtHoleComments.DataChanged Then
      rs_Casing.Fields("Hole_Comments").value = .sHoleComments
      DataChanged = True
    End If
    
    If .txtIntegrityPressure.DataChanged Then
      Set fld = rs_Casing.Fields("Integrity_Test")
      rs_Casing.Fields("Integrity_Test").value = cu.storeY(stbl, fld.Name, .fIntegrityPressure)
      DataChanged = True
    End If
    
    If .txtTestDepth.DataChanged Then
      Set fld = rs_Casing.Fields("Test_Depth")
      rs_Casing.Fields("Test_Depth").value = cu.storeY(stbl, fld.Name, .fTestDepth)
      DataChanged = True
    End If
    
    If .txtTestDepthTVDRT.DataChanged Then
      Set fld = rs_Casing.Fields("Test_Depth_TVDRT")
      rs_Casing.Fields("Test_Depth_TVDRT").value = cu.storeY(stbl, fld.Name, .fTestDepthTVDRT)
      DataChanged = True
    End If
    
    If .dbTestType.DataChanged Then
      rs_Casing.Fields("Test_Type_Code").value = .sTestType
      DataChanged = True
    End If
    If .dtpDateTime.DataChanged Then
      rs_Casing.Fields("TestDateTime").value = .dTestDate
      DataChanged = True
    End If
    If .dtpCsgSetDateTime.DataChanged Then
        rs_Casing.Fields("CsgSetDateTime").value = .dCsgSetDate
        DataChanged = True
    End If
  
  
      If .chkOpenHole.DataChanged Then
         If .bOpenHole Then
            rs_Casing.Fields("Open_Hole").value = 1
         Else
            rs_Casing.Fields("Open_Hole").value = 0
         End If
         DataChanged = True
      End If
  
      If .txtTopDepth.DataChanged Then
         Set fld = rs_Casing.Fields("Casing_Top_Depth")
         rs_Casing.Fields("Casing_Top_Depth").value = cu.storeY(stbl, fld.Name, .fCasingTopDepth)
         DataChanged = True
      End If
  
      If .txtTopDepthTVDRT.DataChanged Then
         Set fld = rs_Casing.Fields("Casing_Top_Depth_TVDRT")
         rs_Casing.Fields("Casing_Top_Depth_TVDRT").value = cu.storeY(stbl, fld.Name, .fCasingTopDepthTVDRT)
         DataChanged = True
      End If
  
   End With
    
exit_sub:
  Exit Sub
  
err_handler:
  If Err.Number = -2147217887 Then
    Err.Clear
    Resume Next
  End If

    ThisModule = Me.Name & ".ReceiveCasingInfo"
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub
        
End Sub

Private Sub SendCasingInfo()
    Dim sCap As String
    
    On Error GoTo err_handler
    
'   Send the current casing information to the Add/Edit screen
     
   With frmCasingAddEdit
      .sString = "" & rs_Casing.Fields("String")
      
      Set fld = rs_Casing.Fields("Casing_Top_Depth")
      .fCasingTopDepth = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblTopDepth.Caption
      .lblTopDepth.Caption = Replace(sCap, "(x", "(" & cu.Label)
      
      Set fld = rs_Casing.Fields("Casing_Top_Depth_TVDRT")
      .fCasingTopDepthTVDRT = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblTopDepthTVDRT.Caption
      .lblTopDepthTVDRT.Caption = Replace(sCap, "(x", "(" & cu.Label)
      
      Set fld = rs_Casing.Fields("Shoe")
      .fShoe = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblShoe.Caption
      '.lblShoe.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      .lblShoe.Caption = Replace(sCap, "(x", "(" & cu.Label)
      
      
      Set fld = rs_Casing.Fields("Shoe_Depth_TVDRT")
      .fShoeTVDRT = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblShoeTVDRT.Caption
      .lblShoeTVDRT.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
      Set fld = rs_Casing.Fields("Weight")
      .fWeight = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblWeight.Caption
      .lblWeight.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
      Set fld = rs_Casing.Fields("Casing_ID")
      .fCasingID = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblCasingID.Caption
      .lblCasingID.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
      Set fld = rs_Casing.Fields("Casing_OD")
      .fCasingOD = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblCasingOD.Caption
      .lblCasingOD.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
      Set fld = rs_Casing.Fields("Hole_Size")
      .fHoleSize = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblHoleSize.Caption
      .lblHoleSize.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
      Set fld = rs_Casing.Fields("Hole_Depth")
      .fHoleDepth = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblHoleDepth.Caption
      .lblHoleDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
        
      Set fld = rs_Casing.Fields("Hole_Depth_TVDRT")
      .fHoleDepthTVDRT = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblHoleDepthTVDRT.Caption
      .lblHoleDepthTVDRT.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
      frmCasingAddEdit.sCasingGrade = "" & rs_Casing.Fields("Casing_Grade").value
      
      Set fld = rs_Casing.Fields("Integrity_Test")
      .fIntegrityPressure = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblIntegrityPressure.Caption
      .lblIntegrityPressure.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
      Set fld = rs_Casing.Fields("Test_Depth")
      .fTestDepth = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblTestDepth.Caption
      .lblTestDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
        
      Set fld = rs_Casing.Fields("Test_Depth_TVDRT")
      .fTestDepthTVDRT = cu.getX(stbl, fld.Name, fld.value)
      sCap = .lblTestDepthTVDRT.Caption
      .lblTestDepthTVDRT.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
      .sTestType = rs_Casing.Fields("Test_Type_Code").value
      .sCasingThread = "" & rs_Casing.Fields("Casing_Thread").value
      
      .dTestDate = rs_Casing.Fields("TestDateTime").value
      .dCsgSetDate = rs_Casing.Fields("CsgSetDateTime").value
      
      If Not IsNull(rs_Casing.Fields("Open_Hole").value) Then
         .bOpenHole = (rs_Casing.Fields("Open_Hole").value <> 0)
      Else
         .bOpenHole = False
      End If
      
      .sCasingComments = IIf(IsNull(rs_Casing.Fields("Casing_Comments").value), "", rs_Casing.Fields("Casing_Comments").value)
      .sHoleComments = IIf(IsNull(rs_Casing.Fields("Hole_Comments").value), "", rs_Casing.Fields("Hole_Comments").value)
   End With
   
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".SendCasingInfo"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub


Private Sub SendCaptionInfo()
Dim sCap As String
Dim sField As String

    On Error GoTo err_handler
    
'   Send the current caption information to the Add/Edit screen
     
    With frmCasingAddEdit
      sField = "Casing_Top_Depth" 'Set fld = rs_Casing.Fields("Casing_Top_Depth")
      sCap = .lblTopDepth.Caption
      '.lblTopDepth.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sFld.Name))
      .lblTopDepth.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
      
      sField = "Casing_Top_Depth_TVDRT" 'Set fld = rs_Casing.Fields("Casing_Top_Depth_TVDRT")
      sCap = .lblTopDepthTVDRT.Caption
      .lblTopDepthTVDRT.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
      
      sField = "Shoe" 'Set fld = rs_Casing.Fields("Shoe")
      sCap = .lblShoe.Caption
      '.lblShoe.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      .lblShoe.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
      
      sField = "Shoe_Depth_TVDRT" 'Set fld = rs_Casing.Fields("Shoe_Depth_TVDRT")
      sCap = .lblShoeTVDRT.Caption
      '.lblShoeTVDRT.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      .lblShoeTVDRT.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
      
      sField = "Weight" 'Set fld = rs_Casing.Fields("Weight")
      sCap = .lblWeight.Caption
      '.lblWeight.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      .lblWeight.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
      
      sField = "Casing_ID" 'Set fld = rs_Casing.Fields("Casing_ID")
      sCap = .lblCasingID.Caption
      '.lblCasingID.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      .lblCasingID.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
      
      sField = "Casing_OD" 'Set fld = rs_Casing.Fields("Casing_OD")
      sCap = .lblCasingOD.Caption
      '.lblCasingOD.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      .lblCasingOD.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
      
      sField = "Hole_Size" 'Set fld = rs_Casing.Fields("Hole_Size")
      sCap = .lblHoleSize.Caption
      '.lblHoleSize.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      .lblHoleSize.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
      
      sField = "Hole_Depth" 'Set fld = rs_Casing.Fields("Hole_Depth")
      sCap = .lblHoleDepth.Caption
      '.lblHoleDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      .lblHoleDepth.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
        
      sField = "Hole_Depth_TVDRT" 'Set fld = rs_Casing.Fields("Hole_Depth_TVDRT")
      sCap = .lblHoleDepthTVDRT.Caption
      '.lblHoleDepthTVDRT.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      .lblHoleDepthTVDRT.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
      
      sField = "Integrity_Test" 'Set fld = rs_Casing.Fields("Integrity_Test")
      sCap = .lblIntegrityPressure.Caption
      '.lblIntegrityPressure.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      .lblIntegrityPressure.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
      
      sField = "Test_Depth" 'Set fld = rs_Casing.Fields("Test_Depth")
      sCap = .lblTestDepth.Caption
      .lblTestDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, sField) & " " & Mid(sCap, InStr(sCap, "(x") + 2)
        
      sField = "Test_Depth_TVDRT" 'Set fld = rs_Casing.Fields("Hole_Depth_TVDRT")
      sCap = .lblTestDepthTVDRT.Caption
      '.lblHoleDepthTVDRT.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      .lblTestDepthTVDRT.Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, sField))
   End With

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendCaptionInfo"
  Resume exit_sub
  
End Sub
Private Sub btnAddCasing_Click()

    Dim iNewSequence As Long
  ' Dim dummy As DAO.Recordset
    
    On Error GoTo err_handler
      
'   Load the edit form
    Load frmCasingAddEdit
    SendCaptionInfo
    frmCasingAddEdit.InitialiseAdd
    frmCasingAddEdit.Show vbModal
    
    If frmCasingAddEdit.Retval = ok Then
            
        If rs_Casing.RecordCount = 0 Then
           iNewSequence = 1
        Else
           rs_Casing.MoveLast
           iNewSequence = rs_Casing.Fields("Seq").value + 1
        End If
            
       
      ' The return values have been validated, add the wellid and
      ' casing sequence and update the database
        rs_Casing.AddNew
        ReceiveCasingInfo
        rs_Casing.Fields("HoleId").value = Current.Well.HoleID
        rs_Casing.Fields("Seq").value = iNewSequence
        rs_Casing.Fields("WCAuto").value = CreateGUID
        rs_Casing.Update
        RWEB_Open
        Set rs_Casing.ActiveConnection = cnRweb
        rs_Casing.UpdateBatch
        Set rs_Casing.ActiveConnection = Nothing
        RWEB_Close
        DataChanged = False
        
   '    rs_Casing.Bookmark = rs_Casing.LastModified
        MaxRow = rs_Casing.RecordCount
        dbgCasing.ReBind
        rs_Casing.MoveLast
   '    rs_Casing.Bookmark = rs_Casing.LastModified
        dbgCasing.Bookmark = MakeBookmark(rs_Casing.AbsolutePosition)
    End If
  
    Unload frmCasingAddEdit
    
    refreshWellSketch
    
'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'         .GetCasingData
'
'         .DetermineDepthScale
'
'         .DrawSketch .picSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")
    
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnAddCasing_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub



Private Sub btnDelete_Click()

  Dim bm_next As Variant
  Dim rpos As Long
    
  On Error GoTo err_handler

  rpos = IndexFromBookmark(dbgCasing.GetBookmark(0), 0)
    
  If rpos >= abs_Start Then
      If (MsgBox("Delete this casing?", vbYesNo + vbQuestion, "Casing Delete") = vbYes) Then
         rs_Casing.AbsolutePosition = rpos
         rs_Casing.Delete
         DataChanged = True
         
        RWEB_Open
        Set rs_Casing.ActiveConnection = cnRweb
        rs_Casing.UpdateBatch
        Set rs_Casing.ActiveConnection = Nothing
        RWEB_Close
        DataChanged = False
         
         MaxRow = rs_Casing.RecordCount
         dbgCasing.ReBind
         If MaxRow > 0 Then
         ' move bookmark off the deleted record!
           If MaxRow < rpos Then
             dbgCasing.MoveLast
             dbgCasing.Bookmark = MakeBookmark(rs_Casing.AbsolutePosition)
           Else
             dbgCasing.ApproxCount = MaxRow
           End If
         Else
           HandleEmptyGrid
         End If
      End If
  End If
      
   refreshWellSketch
   
'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'         .GetCasingData
'
'         .DetermineDepthScale
'
'         .DrawSketch .picSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")

exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".btnDelete_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    
    
End Sub


Private Sub btnEditCasing_Click()
    
    Dim rpos As Long
    Dim bm As Variant
    
    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgCasing.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
        rs_Casing.AbsolutePosition = rpos
        Screen.MousePointer = vbHourglass
        ShowStatus ("Loading Casing Add / Edit Form...")
        Load frmCasingAddEdit
        
      ' Passes the field values for the current record to CasingAddEdit form
        SendCasingInfo
        
        frmCasingAddEdit.InitialiseEdit
        Screen.MousePointer = vbDefault
        ShowStatus ("Ready")
        frmCasingAddEdit.Show vbModal
        
        If frmCasingAddEdit.Retval = ok Then
          Screen.MousePointer = vbHourglass
          ShowStatus ("Saving Data")
      '   The return values have been validated, update the database
      '   rs_Casing.Edit
          ReceiveCasingInfo
          If DataChanged Then
            rs_Casing.Update
            RWEB_Open
            Set rs_Casing.ActiveConnection = cnRweb
            rs_Casing.UpdateBatch
            Set rs_Casing.ActiveConnection = Nothing
            RWEB_Close
            DataChanged = False
            bm = rs_Casing.Bookmark
            dbgCasing.ReBind
            rs_Casing.Bookmark = bm
            dbgCasing.Bookmark = MakeBookmark(rs_Casing.AbsolutePosition)
          End If
        End If
        
        Unload frmCasingAddEdit
        
    End If

   refreshWellSketch
   
'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'         .GetCasingData
'
'         .DetermineDepthScale
'
'         .DrawSketch .picSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")

exit_sub:
  Screen.MousePointer = vbDefault
  ShowStatus ("Ready")
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnEditCasing_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub


Private Sub refreshWellSketch()
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetCasingData
         
         .DetermineDepthScale
         
         .DrawSketch .picSketch
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
End Sub

Private Sub btnOK_Click()
  On Error GoTo err_handler

  If DataChanged Then
    RWEB_Open
    Set rs_Casing.ActiveConnection = cnRweb
    rs_Casing.UpdateBatch
    Set rs_Casing.ActiveConnection = Nothing
    RWEB_Close
  End If
  
  Unload Me

exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".btnOK_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub
    
End Sub


Private Sub SetupGridRecordSet(Optional RecordId As String = "")
Dim sSql As String
Dim sParentFilter As String
Dim i As Integer
    
   On Error GoTo err_handler
    
   ' Get all of the casings for this well
   sSql = "SELECT WCAuto, HoleID, Seq, String, Shoe, Weight, Casing_ID, " _
      & " Casing_OD, Hole_Size, Shoe_Depth_TVDRT, Casing_Grade, " _
      & " Casing_Thread, Hole_Depth, Hole_Depth_TVDRT, Integrity_Test, Test_Type_Code, " _
      & " Test_Depth, Test_Depth_TVDRT, TestDateTime, CsgSetDateTime, L.LLSourceId, D.SourceId " _
      & ",Open_Hole,Casing_Top_Depth,Casing_Top_Depth_TVDRT, Casing_Comments, Hole_Comments " _
      & " FROM (Well_Casing_Table LEFT JOIN (SELECT DISTINCT LLSourceId FROM Lessons_Learnt) L ON Well_Casing_Table.WCAuto = L.LLSourceId) " _
      & " LEFT JOIN (SELECT DISTINCT SourceId FROM Linked_Docs) D ON Well_Casing_Table.WCAuto = D.SourceId " _
      & " WHERE HoleID = " & SqlChar(Current.Well.HoleID)
   
   ' build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For i = 1 To UBound(ParentHoles, 2)
         If Not IsNull(ParentHoles(2, i)) Then
            sParentFilter = sParentFilter _
               & " OR (Well_Casing_Table.HoleID = " & SqlChar(ParentHoles(1, i)) _
               & " AND Well_Casing_Table.Shoe <= " _
               & ParentHoles(2, i) & ") "
         End If
      Next i
   End If
   
   sSql = sSql & sParentFilter & " ORDER BY Seq "
  
    Set rs_Casing = Nothing
    Set rs_Casing = New ADODB.Recordset
    rs_Casing.CursorLocation = adUseClient
    RWEB_Open
    rs_Casing.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_Casing.Properties.Item("Unique Table") = "Well_Casing_Table"
    rs_Casing.Properties("Update Criteria") = adCriteriaKey
    Set rs_Casing.ActiveConnection = Nothing
    RWEB_Close
  
    Set rs_clone = Nothing
    Set rs_clone = New ADODB.Recordset
    Set rs_clone = rs_Casing.Clone
      
    ' setup tdbgrid
    MaxRow = rs_Casing.RecordCount
    MaxCol = 13
  
    dbgCasing.ReBind
    
    
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_Casing.MoveFirst
            rs_Casing.Find "WCAuto = " & SqlChar(RecordId)
            If rs_Casing.EOF Then rs_Casing.MoveLast
        Else
            rs_Casing.MoveLast
        End If
        dbgCasing.Bookmark = MakeBookmark(rs_Casing.AbsolutePosition)
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
      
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
'   frm.LinkModule = Casing
   Discussions Casing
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

Private Sub cmdDocs_Click()
    Dim rpos As Long
    Dim frm As frmDocLinks
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents...")

    Set frm = New frmDocLinks

    rpos = IndexFromBookmark(dbgCasing.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Casing.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID 'rs_Casing.Fields("HoleId").Value
        If Current.Well.HoleID <> rs_Casing.Fields("HoleId").value Then frm.EditMode = 0 'Force View Only Mode
        
        frm.SourceKeyId = rs_Casing.Fields("WCAuto").value
        frm.SourceTableName = "Well_Casing_Table"

        frm.SourceTitle = "Casing"
        frm.SourceItem = rs_Casing.Fields("String").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_Casing.Fields("WCAuto").value
        
    End If
  

exit_sub:
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdDocs_Click"
    Resume exit_sub

End Sub

Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "Casing_Hole"
   Call ConvertGridToExcel(Me, dbgCasing, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdLessons_Click()
    'Lessons Learned Code
    Dim rpos As Long
    Dim frm As frmLessonsLearned
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned...")

    Set frm = New frmLessonsLearned

    rpos = IndexFromBookmark(dbgCasing.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Casing.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID   'rs_Casing.Fields("HoleId").Value
        If Current.Well.HoleID <> rs_Casing.Fields("HoleId").value Then frm.EditMode = 0 'Force View Only Mode
        
        frm.SourceKeyId = rs_Casing.Fields("WCAuto").value
        frm.SourceTableName = "Well_Casing_Table"

        frm.SourceTitle = "Casing"
        frm.SourceItem = rs_Casing.Fields("String").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_Casing.Fields("WCAuto").value
        
    End If
  

exit_sub:
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdLessons_Click"
    Resume exit_sub

End Sub



Private Sub dbgCasing_DblClick()
    If dbgCasing.Bookmark = 0 Then Exit Sub
    Select Case dbgCasing.Col
        Case 11
            cmdLessons_Click
        Case 12
            cmdDocs_Click
        Case Else
            Exit Sub
    End Select
End Sub

Private Sub dbgCasing_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    Dim tmpstyle As TrueDBGrid80.StyleDisp
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_Casing.AbsolutePosition = rpos
        
        If Col = 11 Then
            If Not IsNull(rs_Casing.Fields("LLSourceID").value) Then
                CellStyle.ForegroundPicture = dbgCasing.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = dbgCasing.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True
            End If
        End If

        If Col = 12 Then
            If Not IsNull(rs_Casing.Fields("SourceID").value) Then
                 CellStyle.ForegroundPicture = dbgCasing.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = dbgCasing.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True
             End If
        End If
    End If
        
    Set tmpstyle = Nothing
End Sub

Private Sub dbgCasing_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid80.StyleDisp)

    rs_clone.AbsolutePosition = Int(Bookmark)
    
    If rs_clone!HoleID <> Current.Well.HoleID Then
      RowStyle.BackColor = &H8000000F   'Grey
    Else
      RowStyle.BackColor = &H80000005   'Window Background
    End If
  
End Sub

Private Sub dbgCasing_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

Dim rpos As Long

   On Error GoTo err_handler
  
   rpos = IndexFromBookmark(dbgCasing.GetBookmark(0), 0)
   If rpos >= abs_Start Then
      rs_Casing.AbsolutePosition = rpos
      'Security
      'btnEditCasing.Enabled = bWriteOK And modMain.blnWriteWellMaint And HoleId = rs_Casing!HoleId
      If Current.Well.HoleID = rs_Casing!HoleID Then
         btnEditCasing.Enabled = True  'bWriteOK And modMain.blnWriteWellMaint or View access
      Else
         btnEditCasing.Enabled = False
      End If
      btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Casing!HoleID
   End If
  
exit_sub:
   Exit Sub
  
err_handler:
   ThisModule = Me.Name & ".dbgCasing_RowColChange"
   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub
  
End Sub


Private Sub dbgCasing_SelChange(Cancel As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(dbgCasing.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_Casing.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".dbgCasing_SelChange"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub


Private Sub dbgCasing_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
            '20151008 Erwin
            'Add by Erwin, 8 Oktober 2015, show CasingID,CasingOD,HoleSize in fraction
            If Not IsNull(RowBuf.value(i, j)) Then
               If (j = 4) Then
                     RowBuf.value(i, j) = DoubleToFraction(RowBuf.value(i, j))
               End If
               If (j = 5) Then
                  RowBuf.value(i, j) = DoubleToFraction(RowBuf.value(i, j))
               End If
               If (j = 6) Then
                  RowBuf.value(i, j) = DoubleToFraction(RowBuf.value(i, j))
               End If
            End If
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
      dbgCasing.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgCasing_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub Form_Activate()
    HandleEmptyGrid
End Sub


Private Sub Form_Load()
Dim i As Long
Dim sSql As String
Dim sParentFilter As String
Dim sCap As String
  
   On Error GoTo err_handler
    
   FontFormControls Me
   
   stbl = "Well_Casing_Table"  'one of the parameters for units conversion
   Set cu = frmWellEdit.cu     'object for units conversion
  
   SetupGridRecordSet
  
   'Lessons Learned Code
   With dbgCasing.Columns(11)
      .Width = 21 * Screen.TwipsPerPixelX
      .HeadingStyle.ForegroundPicture = dbgCasing.Styles("Lesson").ForegroundPicture
      .HeadingStyle.ForegroundPicturePosition = dbgCasing.Styles("Lesson").ForegroundPicturePosition
      .HeadingStyle.TransparentForegroundPicture = True
   End With
   
   With dbgCasing.Columns(12)
      .Width = 21 * Screen.TwipsPerPixelX
      .HeadingStyle.ForegroundPicture = dbgCasing.Styles("Document").ForegroundPicture
      .HeadingStyle.ForegroundPicturePosition = dbgCasing.Styles("Document").ForegroundPicturePosition
      .HeadingStyle.TransparentForegroundPicture = True
   End With
   
   '
   'Setup for units labels on grid-column headings
   '
   
   'Shoe Depth MD
   Set fld = rs_Casing.Fields("Shoe")
   sCap = dbgCasing.Columns(1).Caption
   dbgCasing.Columns(1).Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, fld.Name))

   'Shoe Depth TVD
   Set fld = rs_Casing.Fields("Shoe_Depth_TVDRT")
   sCap = dbgCasing.Columns(2).Caption
   dbgCasing.Columns(2).Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, fld.Name))
    
   'Hole Depth MD
   Set fld = rs_Casing.Fields("Hole_Depth")
   sCap = dbgCasing.Columns(3).Caption
   dbgCasing.Columns(3).Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, fld.Name))
    
    
   'Hole Depth tvd
   Set fld = rs_Casing.Fields("Hole_Depth_TVDRT")
   sCap = dbgCasing.Columns(10).Caption
   dbgCasing.Columns(10).Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, fld.Name))
     
   'Hole Size
   Set fld = rs_Casing.Fields("Hole_Size")
   sCap = dbgCasing.Columns(4).Caption
   dbgCasing.Columns(4).Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, fld.Name))
     
   'Casing OD
   Set fld = rs_Casing.Fields("Casing_OD")
   sCap = dbgCasing.Columns(5).Caption
   dbgCasing.Columns(5).Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, fld.Name))
    
   'Casing ID
   Set fld = rs_Casing.Fields("Casing_ID")
   sCap = dbgCasing.Columns(6).Caption
   dbgCasing.Columns(6).Caption = Replace(sCap, "(x", "(" & cu.Label(stbl, fld.Name))
    
    
   ' setup read-write security
   btnAddCasing.Enabled = bWriteOK And modMain.blnWriteWellMaint
   If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then
      btnEditCasing.Caption = "View..."
   End If
   If rs_Casing.RecordCount > 0 Then
      btnEditCasing.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Casing.Fields("HoleId").value
      btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Casing.Fields("HoleId").value
   End If
  
  'xCentre Me
  
    ' ## Check module security
    cmdLessons.Enabled = modMain.blnReadLessons
    cmdDiscuss.Enabled = modMain.blnReadDiscussions
    cmdDocs.Enabled = modMain.blnReadLinkedDocument
exit_sub:
   Exit Sub
   
err_handler:
   ThisModule = Me.Name & ".Form_Load"
   LogError Err.Number, Err.Description, ThisModule
   Resume Next 'exit_sub
  
End Sub


Private Sub Form_Resize()
   'Frame2.Left = Me.ScaleWidth - Frame2.Width - (Screen.TwipsPerPixelX * 6)
   'Frame3.Width = Frame2.Left - Frame3.Left - (Screen.TwipsPerPixelX * 8)
   'dbgSWCLoggingSuites.Width = Frame3.Width - dbgSWCLoggingSuites.Left - (Screen.TwipsPerPixelX * 8)
   
   btnOK.Left = Me.ScaleWidth - btnOK.Width - (Screen.TwipsPerPixelX * 8)
   cmdDiscuss.Left = btnOK.Left - cmdDiscuss.Width - (Screen.TwipsPerPixelX * 8)
   cmdDocs.Left = cmdDiscuss.Left - cmdDocs.Width - (Screen.TwipsPerPixelX * 8)
   cmdLessons.Left = cmdDocs.Left - cmdLessons.Width - (Screen.TwipsPerPixelX * 8)
   cmdExportToExcel.Left = cmdLessons.Left - cmdExportToExcel.Width - (Screen.TwipsPerPixelX * 8)
   
   btnAddCasing.Left = (Screen.TwipsPerPixelX * 8)
   btnEditCasing.Left = btnAddCasing.Left + btnAddCasing.Width + (Screen.TwipsPerPixelX * 8)
   btnDelete.Left = btnEditCasing.Left + btnEditCasing.Width + (Screen.TwipsPerPixelX * 8)
   
   btnAddCasing.Top = Me.ScaleHeight - btnAddCasing.Height - (Screen.TwipsPerPixelY * 6)
   btnEditCasing.Top = btnAddCasing.Top
   btnDelete.Top = btnAddCasing.Top
   cmdLessons.Top = btnAddCasing.Top
   cmdExportToExcel.Top = btnAddCasing.Top
   cmdDocs.Top = btnAddCasing.Top
   cmdDiscuss.Top = btnAddCasing.Top
   btnOK.Top = btnAddCasing.Top
   
   'cmdReport.Left = btnOK.Left
   
   Frame1.Left = (Screen.TwipsPerPixelX * 8)
   Frame1.Width = Me.ScaleWidth - (Screen.TwipsPerPixelX * 14)
   Frame1.Height = btnAddCasing.Top - Frame1.Top - (Screen.TwipsPerPixelY * 8)
   
   dbgCasing.Left = (Screen.TwipsPerPixelX * 8)
   dbgCasing.Width = Frame1.Width - (Screen.TwipsPerPixelX * 16)
   dbgCasing.Height = Frame1.Height - dbgCasing.Top - (Screen.TwipsPerPixelY * 8)
End Sub


Private Sub Form_Unload(Cancel As Integer)
   If rs_Casing.State <> adStateClosed Then
      rs_Casing.Close
   End If
   Set rs_Casing = Nothing
' db.Close
' Set db = Nothing

End Sub
