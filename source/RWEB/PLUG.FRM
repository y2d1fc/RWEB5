VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmPlug 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "View Cement Plugs"
   ClientHeight    =   3450
   ClientLeft      =   1785
   ClientTop       =   1755
   ClientWidth     =   7680
   ControlBox      =   0   'False
   HelpContextID   =   46
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3450
   ScaleWidth      =   7680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   4695
      MaskColor       =   &H00FF00FF&
      Picture         =   "PLUG.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   3000
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   6120
      MaskColor       =   &H00FF00FF&
      Picture         =   "PLUG.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3000
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   5640
      MaskColor       =   &H00FF00FF&
      Picture         =   "PLUG.frx":03B7
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3000
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   5160
      MaskColor       =   &H00FF00FF&
      Picture         =   "PLUG.frx":08A9
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3000
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cement Plugs"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2835
      Left            =   120
      TabIndex        =   7
      Top             =   60
      Width           =   7455
      Begin TrueDBGrid80.TDBGrid dbgPlug 
         Height          =   2475
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   4366
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Plug Number"
         Columns(0).DataField=   "Plug Number"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "  Bottom   (x MDRT)  "
         Columns(1).DataField=   "Bottom"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "    Top      (x MDRT)"
         Columns(2).DataField=   "Top"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Comments"
         Columns(3).DataField=   "Comments"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Plug Name"
         Columns(6).DataField=   "Plug Name"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   7
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=7"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1931"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1852"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8193"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=3"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1508"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1429"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8193"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=5"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=1588"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1508"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8193"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=6"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=4577"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=4498"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=8192"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=7"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4).AllowSizing=0"
         Splits(0)._ColumnProps(30)=   "Column(4)._ColStyle=8196"
         Splits(0)._ColumnProps(31)=   "Column(4).FetchStyle=1"
         Splits(0)._ColumnProps(32)=   "Column(4).Order=1"
         Splits(0)._ColumnProps(33)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(34)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(36)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(37)=   "Column(5).AllowSizing=0"
         Splits(0)._ColumnProps(38)=   "Column(5)._ColStyle=8196"
         Splits(0)._ColumnProps(39)=   "Column(5).FetchStyle=1"
         Splits(0)._ColumnProps(40)=   "Column(5).Order=2"
         Splits(0)._ColumnProps(41)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(42)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(43)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(44)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(45)=   "Column(6).Order=4"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=73,.parent=2,.namedParent=75"
         _StyleDefs(21)  =   "FilterBarStyle:id=76,.parent=1,.namedParent=78"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=74,.parent=73"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=77,.parent=76"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=50,.parent=37,.alignment=2,.locked=-1"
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
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=62,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=66,.parent=37,.alignment=3,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=63,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=64,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=65,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=71,.parent=37,.alignment=3,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=68,.parent=38,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=69,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=70,.parent=41"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=82,.parent=37"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=79,.parent=38"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=80,.parent=39"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=81,.parent=41"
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
         _StyleDefs(79)  =   "Named:id=67:Lesson"
         _StyleDefs(80)  =   ":id=67,.parent=36,.locked=-1,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(81)  =   "Named:id=72:Document"
         _StyleDefs(82)  =   ":id=72,.parent=67,.fgbmp=2"
         _StyleDefs(83)  =   "Named:id=75:RecordSelector"
         _StyleDefs(84)  =   ":id=75,.parent=30"
         _StyleDefs(85)  =   "Named:id=78:FilterBar"
         _StyleDefs(86)  =   ":id=78,.parent=29"
         _StyleDefs(87)  =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
         _StyleDefs(88)  =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
         _StyleDefs(89)  =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
         _StyleDefs(90)  =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
         _StyleDefs(91)  =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
         _StyleDefs(92)  =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
         _StyleDefs(93)  =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
         _StyleDefs(94)  =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
         _StyleDefs(95)  =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
         _StyleDefs(96)  =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
         _StyleDefs(97)  =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
         _StyleDefs(98)  =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
         _StyleDefs(99)  =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
         _StyleDefs(100) =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
         _StyleDefs(101) =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
         _StyleDefs(102) =   "bmp(0):id=2,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(103) =   "bmp(1):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(104) =   "bmp(2):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(105) =   "bmp(3):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
         _StyleDefs(106) =   "bmp(4):id=2,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAISEhAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(107) =   "bmp(5):id=2,//8A//8A//8A/wAAAAAA/8bGxgAAAISEhMbGxsbGxgAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
         _StyleDefs(108) =   "bmp(6):id=2,AAAA/8bGxgAAAAAAAAAAAISEhISEhMbGxv8A//8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA"
         _StyleDefs(109) =   "bmp(7):id=2,/wAA/wAA/wAAAAAAAISEhP8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA/wAA/wAA/wAA/wAA"
         _StyleDefs(110) =   "bmp(8):id=2,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMbGxgAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
         _StyleDefs(111) =   "bmp(9):id=2,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
         _StyleDefs(112) =   "bmp(10):id=2,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(113) =   "bmp(11):id=2,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(114) =   "bmp(12):id=2,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(115) =   "bmp(13):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(116) =   "bmp(14):id=2,//8A//8A//8A/w=="
      End
   End
   Begin VB.CommandButton btnDeletePlug 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   2280
      TabIndex        =   3
      Top             =   3000
      Width           =   975
   End
   Begin VB.CommandButton btnEditPlug 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1200
      TabIndex        =   2
      Top             =   3000
      Width           =   975
   End
   Begin VB.CommandButton btnAddPlug 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   3000
      Width           =   975
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   6600
      TabIndex        =   0
      Top             =   3000
      Width           =   975
   End
End
Attribute VB_Name = "frmPlug"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 46
Option Explicit

Dim rs_Plug As ADODB.Recordset
Dim ThisModule As String
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
Dim DataChanged As Boolean

Private Function GetUserData(Bookmark As Variant, _
        Col As Integer) As Variant
        
'   Function called by tdbgrid UnboundReadDataEx event
   
    Dim index As Long, bm As Variant
    Dim X As Variant
    
    
    On Error GoTo err_handler
        
'   Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        rs_Plug.AbsolutePosition = index
        Select Case Col
            Case 0
              GetUserData = rs_Plug.Fields("Plug_Number").value
            Case 1
              Set fld = rs_Plug.Fields("Bottom")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 2
              Set fld = rs_Plug.Fields("Top_Plug")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 3
              GetUserData = rs_Plug.Fields("Comments").value
            Case 6
              GetUserData = rs_Plug.Fields("Plug_Name").value   'ARS-20130126
            Case Else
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
' design philosophy
   
  If (rs_Plug.RecordCount = 0) Then
    If bWriteOK And modMain.blnWriteWellMaint Then
      If (MsgBox("There are no Cement Plugs. Add one?", vbYesNo, "No Plugs") = vbYes) Then
         btnAddPlug.SetFocus
         SendKeys "~"
      Else
         btnOK.SetFocus
         SendKeys "~"
      End If
    Else
      MsgBox "There are no Cement Plugs.", vbOKOnly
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

Private Sub ReceivePlugInfo()

  On Error GoTo err_handler
    
  With frmPlugAddEdit
    DataChanged = False
  ' Receive the current Plug information from the Add/Edit screen
    If .txtPlugNumber.DataChanged Then
      rs_Plug.Fields("Plug_Number").value = .lPlugNumber
      DataChanged = True
    End If
    If .txtPlugName.DataChanged Then    'ARS-20130126
      rs_Plug.Fields("Plug_Name").value = Trim(.sPlugName)
      DataChanged = True
    End If
    If .txtBottom.DataChanged Then
      Set fld = rs_Plug.Fields("Bottom")
      rs_Plug.Fields("Bottom").value = cu.storeY(stbl, fld.Name, .fBottom)
      DataChanged = True
    End If
    If .txtTop.DataChanged Then
      Set fld = rs_Plug.Fields("Top_Plug")
      rs_Plug.Fields("Top_Plug").value = cu.storeY(stbl, fld.Name, .fTop)
      DataChanged = True
    End If
    ' rs_Plug.Fields("Bottom").Value = frmPlugAddEdit.fBottom
    ' rs_Plug.Fields("Top_Plug").Value = frmPlugAddEdit.fTop
    If .txtComments.DataChanged Then
      rs_Plug.Fields("Comments").value = Trim(.sComments)
      DataChanged = True
    End If
  End With
  
exit_sub:
  Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".ReceivePlugInfo"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub
Private Sub SendCaptionInfo()
Dim sCap As String
    
    On Error GoTo err_handler
    
'   Send the current caption information to the Add/Edit screen
     
    Set fld = rs_Plug.Fields("Bottom")
    sCap = frmPlugAddEdit.lblBottom.Caption
    frmPlugAddEdit.lblBottom.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
      & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
    Set fld = rs_Plug.Fields("Top_Plug")
    sCap = frmPlugAddEdit.lblTop_Plug.Caption
    frmPlugAddEdit.lblTop_Plug.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
      & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
  
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendCaptionInfo"
  Resume Next 'exit_sub
  
End Sub
Private Sub SendPlugInfo()
Dim sCap As String

    On Error GoTo err_handler
  
  ' Send the current Plug information to the Add/Edit screen
    frmPlugAddEdit.lPlugNumber = rs_Plug.Fields("Plug_Number").value
    frmPlugAddEdit.sPlugName = "" & rs_Plug.Fields("Plug_Name").value     'ARS-20130126
    
  ' convert depths into output display units
    Set fld = rs_Plug.Fields("Bottom")
    frmPlugAddEdit.fBottom = cu.getX(stbl, fld.Name, fld.value)
    sCap = frmPlugAddEdit.lblBottom.Caption
    frmPlugAddEdit.lblBottom.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
      & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
       
    Set fld = rs_Plug.Fields("Top_Plug")
    frmPlugAddEdit.fTop = cu.getX(stbl, fld.Name, fld.value)
    sCap = frmPlugAddEdit.lblTop_Plug.Caption
    frmPlugAddEdit.lblTop_Plug.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
      & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
'   frmPlugAddEdit.fBottom = rs_Plug.Fields("Bottom").Value
'   frmPlugAddEdit.fTop = rs_Plug.Fields("Top_Plug").Value

    frmPlugAddEdit.sComments = ""
    If Not IsNull(Trim(rs_Plug.Fields("Comments").value)) Then
      frmPlugAddEdit.sComments = Trim(rs_Plug.Fields("Comments").value)
    End If
    
exit_sub:
  Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".SendPlugInfo"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub
Private Sub btnAddPlug_Click()
    Dim iNewSequence As Long
 '  Dim dummy As DAO.Recordset
    
    On Error GoTo err_handler
    
    Load frmPlugAddEdit
    SendCaptionInfo
    frmPlugAddEdit.InitialiseAdd
    frmPlugAddEdit.Show vbModal
    
    If frmPlugAddEdit.Retval = ok Then
      ' Get the new sequence number
      ' The new sequence number is one larger
      ' than the lowest sequence number for all
      ' of the wells, not just the current one
      ' Set dummy = db.OpenRecordset("SELECT Max(Sequence) as MaxOfSequence " _
      '   & "FROM Well_Abandonment_Plug_Table WHERE [Well Sequence] = " _
      '   & Str$(WellID), dbOpenForwardOnly)
      ' If dummy.RecordCount = 0 Or IsNull(dummy!MaxOfSequence) Then
        If rs_Plug.RecordCount = 0 Then
          iNewSequence = 1
        Else
          rs_Plug.MoveLast
          iNewSequence = rs_Plug!Seq + 1
        End If
        
      ' The return values have been validated, add the wellid and
      ' Plug sequence and update the database
        
        rs_Plug.AddNew
        ReceivePlugInfo
        rs_Plug.Fields("PTAuto").value = CreateGUID
        rs_Plug.Fields("HoleId").value = Current.Well.HoleID
        rs_Plug.Fields("Seq").value = iNewSequence
        rs_Plug.Update
        RWEB_Open
        Set rs_Plug.ActiveConnection = cnRweb
        rs_Plug.UpdateBatch
        Set rs_Plug.ActiveConnection = Nothing
        RWEB_Close
        DataChanged = False
        
       
        MaxRow = rs_Plug.RecordCount
        dbgPlug.ReBind
        If MaxRow > 0 Then
          rs_Plug.MoveLast
          dbgPlug.Bookmark = MakeBookmark(rs_Plug.AbsolutePosition)
        End If
        
        refreshWellSketch
'      'Update Well Sketch
'      Screen.MousePointer = vbHourglass
'      ShowStatus ("Updating Well Sketch...")
'      If IsFormLoaded("frmWellSketch") Then
'         With frmWellSketch
'            .GetPlugData
'
'            .DetermineDepthScale
'
'            .DrawSketch .picSketch
'         End With
'      End If
'      Screen.MousePointer = vbDefault
'      ShowStatus ("Ready")
    End If
    
    Unload frmPlugAddEdit
    
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnAddPlug_Click"
  Resume exit_sub
  
  
End Sub


Private Sub refreshWellSketch()
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetPlugData
         
         .DetermineDepthScale
         
         .DrawSketch .picSketch
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
End Sub

Private Sub btnDeletePlug_Click()
    Dim bm_next As Variant
    Dim rpos As Long
    
    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgPlug.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then

      If (MsgBox("Delete this Plug?", vbYesNo + vbQuestion, "Confirm Delete") = vbYes) Then
         
         rs_Plug.AbsolutePosition = rpos
     
         rs_Plug.Delete
         RWEB_Open
         Set rs_Plug.ActiveConnection = cnRweb
         rs_Plug.UpdateBatch
         Set rs_Plug.ActiveConnection = Nothing
         RWEB_Close
         DataChanged = False
         
         MaxRow = rs_Plug.RecordCount
         dbgPlug.ReBind
         If rs_Plug.RecordCount > 0 Then
           If MaxRow < rpos Then
         '   move bookmark off the deleted record!
             rs_Plug.MoveLast
             dbgPlug.Bookmark = MakeBookmark(rs_Plug.AbsolutePosition)
           Else
             dbgPlug.ApproxCount = MaxRow
           End If
         Else
           HandleEmptyGrid
         End If
         
         refreshWellSketch
'         'Update Well Sketch
'         Screen.MousePointer = vbHourglass
'         ShowStatus ("Updating Well Sketch...")
'         If IsFormLoaded("frmWellSketch") Then
'            With frmWellSketch
'               .GetPlugData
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
    
exit_sub:
   RWEB_Close
    Exit Sub

err_handler:
    ThisModule = Me.Name & ".btnDeletePlug_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub



Private Sub btnEditPlug_Click()

 '  Dim dummy As Integer
    Dim bm As Variant, rpos As Long
    
    On Error GoTo err_handler
    
    bm = dbgPlug.GetBookmark(0)
    rpos = IndexFromBookmark(bm, 0)
    If rpos >= abs_Start Then
    
        rs_Plug.AbsolutePosition = rpos
        Load frmPlugAddEdit
        SendPlugInfo
        frmPlugAddEdit.InitialiseEdit
        frmPlugAddEdit.Show vbModal
        If frmPlugAddEdit.Retval = ok Then
          ' The return values have been validated, update the database
          ' rs_Plug.Edit
            ReceivePlugInfo
            If DataChanged Then
              rs_Plug.Update
              RWEB_Open
              Set rs_Plug.ActiveConnection = cnRweb
              rs_Plug.UpdateBatch
              Set rs_Plug.ActiveConnection = Nothing
              RWEB_Close
              DataChanged = False
              bm = rs_Plug.Bookmark
              dbgPlug.ReBind
              rs_Plug.Bookmark = bm
              dbgPlug.Bookmark = MakeBookmark(rs_Plug.AbsolutePosition)
            
               refreshWellSketch
'               'Update Well Sketch
'               Screen.MousePointer = vbHourglass
'               ShowStatus ("Updating Well Sketch...")
'               If IsFormLoaded("frmWellSketch") Then
'                  With frmWellSketch
'                     .GetPlugData
'
'                     .DetermineDepthScale
'
'                     .DrawSketch .picSketch
'                  End With
'               End If
'               Screen.MousePointer = vbDefault
'               ShowStatus ("Ready")
            End If
        
        End If
          
    End If
    
    Unload frmPlugAddEdit
    
exit_sub:
   RWEB_Close
    Exit Sub

err_handler:
    ThisModule = Me.Name & ".btnEditPlug_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub btnOK_Click()

  On Error GoTo err_handler
  
  If DataChanged Then
    RWEB_Open
    Set rs_Plug.ActiveConnection = cnRweb
    rs_Plug.UpdateBatch
    Set rs_Plug.ActiveConnection = Nothing
    RWEB_Close
  End If
  
  Unload Me
  
exit_sub:
   RWEB_Close
  Exit Sub

err_handler:
  ThisModule = Me.Name & ".btnOK_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    
End Sub
Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    On Error GoTo err_handler
    
    ' retrieve plugs recordset
    'ARS-20130126: add Plug_Name field in query
    sSql = "SELECT PTAuto, HoleID, Seq, Plug_Number, Plug_Name, Bottom, Top_Plug, Comments, L.LLSourceId, D.SourceId " _
        & " FROM (Well_Abandonment_Plug_Table " _
        & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Well_Abandonment_Plug_Table.PTAuto = L.LLSourceId) " _
        & " Left Join (Select Distinct SourceId from Linked_Docs) D on Well_Abandonment_Plug_Table.PTAuto = D.SourceId " _
        & " WHERE HoleId = " & SqlChar(Current.Well.HoleID) _
        & " ORDER BY Seq ASC"
  
    Set rs_Plug = Nothing
    Set rs_Plug = New ADODB.Recordset
    rs_Plug.CursorLocation = adUseClient
    RWEB_Open
    rs_Plug.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_Plug.Properties.Item("Unique Table") = "Well_Abandonment_Plug_Table"
    rs_Plug.Properties("Update Criteria") = adCriteriaKey
    Set rs_Plug.ActiveConnection = Nothing
    RWEB_Close
  
    'Setup tdbgrid
    MaxRow = rs_Plug.RecordCount
    MaxCol = 7
    
    dbgPlug.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_Plug.MoveFirst
            rs_Plug.Find "PTAuto = " & SqlChar(RecordId)
            If rs_Plug.EOF Then rs_Plug.MoveLast
        Else
            rs_Plug.MoveLast
        End If
        dbgPlug.Bookmark = MakeBookmark(rs_Plug.AbsolutePosition)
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
'   frm.LinkModule = Plugs
   Discussions Plugs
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

    rpos = IndexFromBookmark(dbgPlug.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Plug.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID 'rs_Plug.Fields("HoleId").Value
        If Current.Well.HoleID <> rs_Plug.Fields("HoleId").value Then frm.EditMode = 0 'Force View Only Mode
        
        frm.SourceKeyId = rs_Plug.Fields("PTAuto").value
        frm.SourceTableName = "Well_Abandonment_Plug_Table"

        frm.SourceTitle = "Plug"
        frm.SourceItem = rs_Plug.Fields("Plug_Number").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_Plug.Fields("PTAuto").value
    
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
   
   sExportFileName = "Plugs"
   Call ConvertGridToExcel(Me, dbgPlug, sLocalPath, sExportFileName)
   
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

    rpos = IndexFromBookmark(dbgPlug.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Plug.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = rs_Plug.Fields("HoleId").value
        If Current.Well.HoleID <> rs_Plug.Fields("HoleId").value Then frm.EditMode = 0 'Force View Only Mode
        
        frm.SourceKeyId = rs_Plug.Fields("PTAuto").value
        frm.SourceTableName = "Well_Abandonment_Plug_Table"

        frm.SourceTitle = "Plug"
        frm.SourceItem = rs_Plug.Fields("Plug_Number").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_Plug.Fields("PTAuto").value
    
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

Private Sub dbgPlug_DblClick()
    If dbgPlug.Bookmark = 0 Then Exit Sub
    Select Case dbgPlug.Col
        Case 4
            cmdLessons_Click
        Case 5
            cmdDocs_Click
        Case Else
            Exit Sub
    End Select
End Sub

Private Sub dbgPlug_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_Plug.AbsolutePosition = rpos
        
        If Col = 4 Then
            If Not IsNull(rs_Plug.Fields("LLSourceID").value) Then
                CellStyle.ForegroundPicture = dbgPlug.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = dbgPlug.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True
            End If
        End If

        If Col = 5 Then
            If Not IsNull(rs_Plug.Fields("SourceID").value) Then
                 CellStyle.ForegroundPicture = dbgPlug.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = dbgPlug.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True
             End If
        End If
    End If
        
End Sub

Private Sub dbgPlug_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(dbgPlug.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_Plug.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".dbgPlug_RowColChange"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub

End Sub
Private Sub dbgPlug_SelChange(Cancel As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(dbgPlug.GetBookmark(0), abs_Start)
  If rpos >= abs_Start Then _
    rs_Plug.AbsolutePosition = rpos
    
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".dbgPlug_SelChange"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub


Private Sub dbgPlug_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
     dbgPlug.ApproxCount = MaxRow
     
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".dbgPlug_UnboundReadDataEx"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub Form_Activate()
    HandleEmptyGrid
End Sub


Private Sub Form_Load()
  Dim sSql As String
  Dim sCap As String
    
  On Error GoTo err_handler
   
   FontFormControls Me
  
  DataChanged = False
  
' set units conversion object
  Set cu = frmWellEdit.cu
  stbl = "Well_Abandonment_Plug_Table"

  SetupGridRecordSet

  'Lessons Learned Code
  dbgPlug.Columns(4).Width = 21 * Screen.TwipsPerPixelX
  dbgPlug.Columns(4).HeadingStyle.ForegroundPicture = dbgPlug.Styles("Lesson").ForegroundPicture
  dbgPlug.Columns(4).HeadingStyle.ForegroundPicturePosition = dbgPlug.Styles("Lesson").ForegroundPicturePosition
  dbgPlug.Columns(4).HeadingStyle.TransparentForegroundPicture = True

  dbgPlug.Columns(5).Width = 21 * Screen.TwipsPerPixelX
  dbgPlug.Columns(5).HeadingStyle.ForegroundPicture = dbgPlug.Styles("Document").ForegroundPicture
  dbgPlug.Columns(5).HeadingStyle.ForegroundPicturePosition = dbgPlug.Styles("Document").ForegroundPicturePosition
  dbgPlug.Columns(5).HeadingStyle.TransparentForegroundPicture = True

'
' set units labels on grid-column headings
'
' Bottom plug depth MD
  Set fld = rs_Plug!Bottom
  sCap = dbgPlug.Columns(1).Caption
  dbgPlug.Columns(1).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
 'Top plug depth MD
  Set fld = rs_Plug!Top_Plug
  sCap = dbgPlug.Columns(2).Caption
  dbgPlug.Columns(2).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
           

   ' setup read-write security
   btnAddPlug.Enabled = bWriteOK And modMain.blnWriteWellMaint
   btnDeletePlug.Enabled = bWriteOK And modMain.blnWriteWellMaint
  
   If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then
      btnEditPlug.Caption = "&View..."
   End If
  
   'btnEditPlug.Enabled = bWriteOK And modMain.blnWriteWellMaint
   btnEditPlug.Enabled = True
 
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

Private Sub Form_Unload(Cancel As Integer)
   If rs_Plug.State <> adStateClosed Then
      rs_Plug.Close
   End If
   Set rs_Plug = Nothing
'  db.Close
'  Set db = Nothing

'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'         .GetPlugData
'
'         .DetermineDepthScale
'
'         .DrawSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")

End Sub
