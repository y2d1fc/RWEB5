VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmContractors 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Contractors"
   ClientHeight    =   5025
   ClientLeft      =   1965
   ClientTop       =   2295
   ClientWidth     =   8070
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   HelpContextID   =   48
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5025
   ScaleWidth      =   8070
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   4965
      MaskColor       =   &H00FF00FF&
      Picture         =   "CONTRACT.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   4530
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   6360
      MaskColor       =   &H00FF00FF&
      Picture         =   "CONTRACT.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4530
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   5910
      MaskColor       =   &H00FF00FF&
      Picture         =   "CONTRACT.frx":03B7
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4530
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   5430
      MaskColor       =   &H00FF00FF&
      Picture         =   "CONTRACT.frx":08A9
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4530
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   6840
      TabIndex        =   8
      Top             =   4530
      Width           =   1095
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   2640
      TabIndex        =   4
      Top             =   4530
      Width           =   1095
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1440
      TabIndex        =   3
      Top             =   4530
      Width           =   1095
   End
   Begin VB.CommandButton btnAddNew 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   4530
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Contractors"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4245
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7815
      Begin TrueDBGrid80.TDBGrid dbgContractors 
         Bindings        =   "CONTRACT.frx":0D9B
         Height          =   3885
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   7575
         _ExtentX        =   13361
         _ExtentY        =   6853
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Contractor Name"
         Columns(0).DataField=   "Contractor Name"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Contractor Service"
         Columns(1).DataField=   "Contractor Service"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Equipment Name"
         Columns(2).DataField=   "Equipment Name"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Equipment Number"
         Columns(3).DataField=   "Equipment Number"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Address"
         Columns(4).DataField=   "Address"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   7
         Splits(0)._UserFlags=   0
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=7"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=3651"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=3572"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8192"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=3"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=3651"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=3572"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8192"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=4"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8192"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=5"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=1799"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=1720"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=8193"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=6"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=4313"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=4233"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=8192"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=7"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5).AllowSizing=0"
         Splits(0)._ColumnProps(36)=   "Column(5)._ColStyle=8196"
         Splits(0)._ColumnProps(37)=   "Column(5).FetchStyle=1"
         Splits(0)._ColumnProps(38)=   "Column(5).Order=1"
         Splits(0)._ColumnProps(39)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(40)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(41)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(42)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(43)=   "Column(6).AllowSizing=0"
         Splits(0)._ColumnProps(44)=   "Column(6)._ColStyle=8196"
         Splits(0)._ColumnProps(45)=   "Column(6).FetchStyle=1"
         Splits(0)._ColumnProps(46)=   "Column(6).Order=2"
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
         _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=77,.parent=2,.namedParent=79"
         _StyleDefs(21)  =   "FilterBarStyle:id=80,.parent=1,.namedParent=82"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=78,.parent=77"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=81,.parent=80"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=50,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=47,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=48,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=49,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=54,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=53,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=58,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=62,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=66,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=63,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=64,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=65,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=70,.parent=37,.alignment=3,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=38,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=41"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=75,.parent=37,.alignment=3,.locked=-1"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=72,.parent=38,.alignment=3"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=73,.parent=39,.alignment=3"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=74,.parent=41"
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
         _StyleDefs(79)  =   "Named:id=71:Lesson"
         _StyleDefs(80)  =   ":id=71,.parent=29,.locked=-1,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(81)  =   "Named:id=76:Document"
         _StyleDefs(82)  =   ":id=76,.parent=71,.fgbmp=3,.bgbmp=2"
         _StyleDefs(83)  =   "Named:id=79:RecordSelector"
         _StyleDefs(84)  =   ":id=79,.parent=30"
         _StyleDefs(85)  =   "Named:id=82:FilterBar"
         _StyleDefs(86)  =   ":id=82,.parent=29"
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
         _StyleDefs(117) =   "bmp(0):id=3,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(118) =   "bmp(1):id=3,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(119) =   "bmp(2):id=3,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(120) =   "bmp(3):id=3,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
         _StyleDefs(121) =   "bmp(4):id=3,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAISEhAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(122) =   "bmp(5):id=3,//8A//8A//8A/wAAAAAA/8bGxgAAAISEhMbGxsbGxgAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
         _StyleDefs(123) =   "bmp(6):id=3,AAAA/8bGxgAAAAAAAAAAAISEhISEhMbGxv8A//8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA"
         _StyleDefs(124) =   "bmp(7):id=3,/wAA/wAA/wAAAAAAAISEhP8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA/wAA/wAA/wAA/wAA"
         _StyleDefs(125) =   "bmp(8):id=3,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMbGxgAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
         _StyleDefs(126) =   "bmp(9):id=3,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
         _StyleDefs(127) =   "bmp(10):id=3,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(128) =   "bmp(11):id=3,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(129) =   "bmp(12):id=3,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(130) =   "bmp(13):id=3,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(131) =   "bmp(14):id=3,//8A//8A//8A/w=="
      End
   End
End
Attribute VB_Name = "frmContractors"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 48
Option Explicit

Dim rs_Link As ADODB.Recordset
Dim rs_Contractors As ADODB.Recordset
Dim ThisModule As String
Dim DataChanged As Boolean


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long
    
    On Error GoTo err_handler
        
    'Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
        'Cell position is invalid, so just return null to indicate failure
        GetUserData = Null
    Else
        
        rs_Contractors.AbsolutePosition = index
    
        Select Case Col
            Case 0
              If Not IsNull(rs_Contractors!ContractorTypeLinkID) Then
                rs_Link.Filter = "ContractorTypeLinkID=" & SqlChar(rs_Contractors!ContractorTypeLinkID)
                If rs_Link.RecordCount > 0 Then
                  GetUserData = rs_Link![ContractorID]
                Else
                  GetUserData = Null
                End If
              Else
                  GetUserData = Null
              End If
            Case 1
              If Not IsNull(rs_Contractors!ContractorTypeLinkID) Then
                rs_Link.Filter = "ContractorTypeLinkID=" & SqlChar(rs_Contractors!ContractorTypeLinkID)
                If rs_Link.RecordCount > 0 Then
                  GetUserData = rs_Link![ContractorTypeID]
                Else
                  GetUserData = Null
                End If
              Else
                GetUserData = Null
              End If
            Case 2: GetUserData = rs_Contractors!Equipment_Name
            Case 3: GetUserData = rs_Contractors!Equipment_Number
            Case 4
              If Not IsNull(rs_Contractors!ContractorTypeLinkID) Then
                rs_Link.Filter = "ContractorTypeLinkID=" & SqlChar(rs_Contractors!ContractorTypeLinkID)
                If rs_Link.RecordCount > 0 Then
                  GetUserData = rs_Link![ContractorID]
                Else
                  GetUserData = Null
                End If
              Else
                GetUserData = Null
              End If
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
      ThisModule = Me.Name & ".GetUuserData"
      LogError Err.Number, Err.Description, ThisModule
   End If
   Resume exit_function
Resume Next
End Function


Private Sub HandleEmptyGrid()
    ' Handles the "empty grid = show add/edit form design philosophy
    
    On Error GoTo err_handler
    
    If (rs_Contractors.RecordCount = 0) Then
        If bWriteOK And modMain.blnWriteWellMaint Then
            If (MsgBox("There are no contractors. Add contractor?", vbYesNo, "No Contractor") = vbYes) Then
                btnAddNew.SetFocus
                SendKeys "~"
            Else
                btnOK.SetFocus
                SendKeys "~"
            End If
        Else
            MsgBox "There are no contractors.", vbOKOnly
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


Private Sub btnAddNew_Click()
Dim iNewSequence As Long

    On Error GoTo err_handler
    
    Load frmContractorsAE
    frmContractorsAE.InitialiseAdd
    frmContractorsAE.Show vbModal, Me
    
    If frmContractorsAE.Retval = ok Then
    
        'Get the new sequence number
        'The new sequence number is one larger
        'than the lowest sequence number for all
        'of the wells, not just the current one
        'Set dummy1 = db.OpenRecordset("SELECT Max([Sequence]) AS MaxOfSequence " _
            & "FROM Contractors_Table WHERE [Well Sequence]=" & Str$(WellID) _
            , dbOpenForwardOnly)
        'If dummy1.RecordCount = 0 Or IsNull(dummy1!MaxOfSequence) Then
        If rs_Contractors.RecordCount = 0 Then
            iNewSequence = 1
        Else
            rs_Contractors.MoveLast
            iNewSequence = rs_Contractors!Seq + 1
        End If
        'dummy1.Close
        'Set dummy1 = Nothing
        
        'The return values have been validated, add the wellid and
        'contractor sequence and update the database
        rs_Contractors.AddNew
        
        ReceiveContractorInfo
        
        rs_Contractors.Fields("WCAuto").value = CreateGUID
        rs_Contractors.Fields("HoleId").value = Current.Well.HoleID
        rs_Contractors.Fields("Seq").value = iNewSequence
        rs_Contractors.Update
        RWEB_Open
        Set rs_Contractors.ActiveConnection = cnRweb
        rs_Contractors.UpdateBatch
        Set rs_Contractors.ActiveConnection = Nothing
         RWEB_Close
        DataChanged = False
               
        'reset grid
        rs_Contractors.Filter = ""
        MaxRow = rs_Contractors.RecordCount
        dbgContractors.ReBind
        'rs_Contractors.Bookmark = rs_Contractors.LastModified
        rs_Contractors.MoveLast
        dbgContractors.Bookmark = MakeBookmark(rs_Contractors.AbsolutePosition)
        
        btnEdit.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Contractors.RecordCount > 0
        btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Contractors.RecordCount > 0
        
    End If
    
    Unload frmContractorsAE
    
exit_sub:
   RWEB_Close
    Exit Sub

err_handler:
    ThisModule = Me.Name & ".btnAddNew_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub


Private Sub btnDelete_Click()
Dim bm_next As Variant
Dim rpos As Long

    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgContractors.GetBookmark(0), 0)

    If rpos >= abs_Start Then
        If (MsgBox("Delete this Contractor?", vbYesNo + vbQuestion, "Contractor Delete") = vbYes) Then

            rs_Contractors.AbsolutePosition = rpos
            
            rs_Contractors.Delete
            RWEB_Open
            Set rs_Contractors.ActiveConnection = cnRweb
            rs_Contractors.UpdateBatch
            Set rs_Contractors.ActiveConnection = Nothing
            RWEB_Close
            DataChanged = False
          
            MaxRow = rs_Contractors.RecordCount
            dbgContractors.ReBind
            If rs_Contractors.RecordCount > 0 Then
              If MaxRow < rpos Then
              ' move bookmark off the deleted record!
                rs_Contractors.MoveLast
                dbgContractors.Bookmark = MakeBookmark(rs_Contractors.AbsolutePosition)
              Else
                dbgContractors.ApproxCount = MaxRow
              End If
            Else
              HandleEmptyGrid
            End If
            
            btnEdit.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Contractors.RecordCount > 0
            btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Contractors.RecordCount > 0
            
            
             
        End If
    End If

exit_sub:
   RWEB_Close
    Exit Sub

err_handler:
    ThisModule = Me.Name & ".btnDelete_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub


Private Sub btnEdit_Click()
Dim rpos As Long
Dim bm As Variant
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgContractors.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
    
        rs_Contractors.AbsolutePosition = rpos
        bm = rs_Contractors.Bookmark
        
        ' Pass the field values for the current record to AddEdit form
        Load frmContractorsAE
        
        SendContractorInfo
        frmContractorsAE.InitialiseEdit
        frmContractorsAE.Show vbModal, Me
        
        If frmContractorsAE.Retval = ok Then
            ' The return values have been validated, update the database
            ' rs_Contractors.Edit
            ReceiveContractorInfo
            If DataChanged Then
              rs_Contractors.Update
              RWEB_Open
              Set rs_Contractors.ActiveConnection = cnRweb
              rs_Contractors.UpdateBatch
              Set rs_Contractors.ActiveConnection = Nothing
              RWEB_Close
              DataChanged = False
              dbgContractors.ReBind
            '  rs_Contractors.Bookmark = rs_Contractors.LastModified
              rs_Contractors.Bookmark = bm
              dbgContractors.Bookmark = MakeBookmark(rs_Contractors.AbsolutePosition)
            End If
        End If
    
        Unload frmContractorsAE
        
    End If
    
exit_sub:
   RWEB_Close
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".btnEdit_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub
  
End Sub


Private Sub btnOK_Click()
    On Error GoTo err_handler
    
    If DataChanged Then
        RWEB_Open
        Set rs_Contractors.ActiveConnection = cnRweb
        rs_Contractors.UpdateBatch
        Set rs_Contractors.ActiveConnection = Nothing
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
'   frm.LinkModule = Contractors
   Discussions Contractors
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

    rpos = IndexFromBookmark(dbgContractors.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Contractors.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        frm.EditMode = 1 'Edit Mode (not view only mode)
        
        frm.SourceKeyId = rs_Contractors.Fields("WCAuto").value
        frm.SourceTableName = "Contractors_Table"

        frm.SourceTitle = "Contractor"
        frm.SourceItem = dbgContractors.Columns(0).Text
       
        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_Contractors.Fields("WCAuto").value
    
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
   
   sExportFileName = "Contractor"
   Call ConvertGridToExcel(Me, dbgContractors, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdLessons_Click()
    
    'Lessons Learnt Code
    Dim rpos As Long
    Dim frm As frmLessonsLearned
    Dim cItem As TrueDBGrid80.ValueItem
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned...")

    Set frm = New frmLessonsLearned

    rpos = IndexFromBookmark(dbgContractors.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Contractors.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        frm.EditMode = 1 'Edit Mode (not view only mode)
        
        frm.SourceKeyId = rs_Contractors.Fields("WCAuto").value
        frm.SourceTableName = "Contractors_Table"

        frm.SourceTitle = "Contractor"
        frm.SourceItem = dbgContractors.Columns(0).Text
       
        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
       
        SetupGridRecordSet rs_Contractors.Fields("WCAuto").value
    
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

Private Sub dbgContractors_DblClick()
    
    If dbgContractors.Bookmark = 0 Then Exit Sub
    
    Select Case dbgContractors.Col
        Case 5
            cmdLessons_Click
        Case 6
            cmdDocs_Click
        Case Else
            Exit Sub
    End Select
    
End Sub

Private Sub dbgContractors_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_Contractors.AbsolutePosition = rpos
        
        If Col = 5 Then
            If Not IsNull(rs_Contractors.Fields("LLSourceID").value) Then
                CellStyle.ForegroundPicture = dbgContractors.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = dbgContractors.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True
            End If
        End If

        If Col = 6 Then
            If Not IsNull(rs_Contractors.Fields("SourceID").value) Then
                 CellStyle.ForegroundPicture = dbgContractors.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = dbgContractors.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True
             End If
        End If
    End If
        

End Sub

Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    On Error GoTo err_handler
    
  
    'sSQL = "SELECT WCAuto, HoleID, Seq, ContractorTypeLinkID, " _
        & "   Equipment_Name, Equipment_Number, L.LLSourceId, D.SourceId " _
        & " FROM Contractors_Table " _
        & " LEFT JOIN (Select Distinct LLSourceId from Lessons_Learnt) L on WCAuto = L.LLSourceId " _
        & " LEFT JOIN (Select Distinct SourceId from Linked_Docs) D on WCAuto = D.SourceId " _
        & " WHERE HoleId = " & SqlChar(HoleId) _
        & " ORDER BY Seq ASC"
    sSql = "SELECT WCAuto, HoleID, Seq, ContractorTypeLinkID, " _
        & "   Equipment_Name, Equipment_Number, L.LLSourceId, D.SourceId " _
        & " FROM (Contractors_Table " _
        & " LEFT JOIN (Select Distinct LLSourceId from Lessons_Learnt) L on Contractors_Table.WCAuto = L.LLSourceId) " _
        & " LEFT JOIN (Select Distinct SourceId from Linked_Docs) D on Contractors_Table.WCAuto = D.SourceId " _
        & " WHERE HoleId = " & SqlChar(Current.Well.HoleID) _
        & " ORDER BY Seq ASC"
   
    Set rs_Contractors = Nothing
    Set rs_Contractors = New ADODB.Recordset
    rs_Contractors.CursorLocation = adUseClient
    RWEB_Open
    rs_Contractors.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_Contractors.Properties.Item("Unique Table") = "Contractors_Table"
    rs_Contractors.Properties("Update Criteria") = adCriteriaKey
    Set rs_Contractors.ActiveConnection = Nothing
    
    'setup recordset to link contractors and service types
    sSql = "SELECT ContractorTypeLinkID, ContractorTypeID, ContractorID From LU_ContractorTypeLink "
    
    Set rs_Link = Nothing
    Set rs_Link = New ADODB.Recordset
    rs_Link.CursorLocation = adUseClient
    rs_Link.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText

    rs_Link.Properties("Update Criteria") = adCriteriaKey
    Set rs_Link.ActiveConnection = Nothing
    RWEB_Close
    
    MaxRow = rs_Contractors.RecordCount
    MaxCol = 7
    dbgContractors.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_Contractors.MoveFirst
            rs_Contractors.Find "WCAuto = " & SqlChar(RecordId)
            If rs_Contractors.EOF Then rs_Contractors.MoveLast
        Else
            rs_Contractors.MoveLast
        End If
        dbgContractors.Bookmark = MakeBookmark(rs_Contractors.AbsolutePosition)
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
      
End Sub


Private Sub dbgContractors_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim rpos As Long

    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgContractors.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Contractors.AbsolutePosition = rpos
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".dbgContractors_RowColChange"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub dbgContractors_SelChange(Cancel As Integer)
Dim rpos As Long

    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgContractors.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Contractors.AbsolutePosition = rpos
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".dbgContractors_SelChange"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub ReceiveContractorInfo()
Dim newPKey As String
    

    'Receive the current contractor information from the Add/Edit screen
    On Error GoTo err_handler

    
With frmContractorsAE
    DataChanged = False
    If .dbServiceType.DataChanged Or .dbContractorName.DataChanged Then
        rs_Contractors.Fields("ContractorTypeLinkID") = frmContractorsAE.sContractorTypeLinkID
        DataChanged = True
    End If
    If .txtUnitName.DataChanged Then
        rs_Contractors.Fields("Equipment_Name").value = frmContractorsAE.sEquipmentName
        DataChanged = True
    End If
    If .txtUnitNumber.DataChanged Then
        rs_Contractors.Fields("Equipment_Number").value = frmContractorsAE.sEquipmentNumber
        DataChanged = True
    End If
        ' rs_Contractors.Fields("Address").Value = frmContractorsAE.mAddress
End With
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".ReceiveContractorInfo"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub

End Sub


Private Sub SendContractorInfo()
  
    'Send the current Contractor information to the Add/Edit screen
    
    On Error GoTo err_handler
    
    If Not IsNull(rs_Contractors!ContractorTypeLinkID) Then
        rs_Link.Filter = "ContractorTypeLinkID=" & SqlChar(rs_Contractors!ContractorTypeLinkID)
        If rs_Link.RecordCount > 0 Then
            frmContractorsAE.sContractorName = rs_Link!ContractorID
            frmContractorsAE.sContractorService = rs_Link!ContractorTypeID
            frmContractorsAE.sContractorTypeLinkID = ""
            If Not IsNull(rs_Contractors!ContractorTypeLinkID) Then
                frmContractorsAE.sContractorTypeLinkID = rs_Contractors!ContractorTypeLinkID
            End If
        Else
            frmContractorsAE.sContractorName = Null
            frmContractorsAE.sContractorService = Null
        End If
    Else
        frmContractorsAE.sContractorName = Null
        frmContractorsAE.sContractorService = Null
    End If
      
    frmContractorsAE.sEquipmentName = rs_Contractors.Fields("Equipment_Name").value
    frmContractorsAE.sEquipmentNumber = rs_Contractors.Fields("Equipment_Number").value
    
    
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".SendContractorInfo"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
Resume Next
End Sub


Private Sub SetGridColumns()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim cItem As TrueDBGrid80.ValueItem
Dim sAddress As String
   
    On Error GoTo err_handler
    
    'Lessons Learnt Code
    dbgContractors.Columns(5).Width = 21 * Screen.TwipsPerPixelX
    dbgContractors.Columns(5).HeadingStyle.ForegroundPicture = dbgContractors.Styles("Lesson").ForegroundPicture
    dbgContractors.Columns(5).HeadingStyle.ForegroundPicturePosition = dbgContractors.Styles("Lesson").ForegroundPicturePosition
    dbgContractors.Columns(5).HeadingStyle.TransparentForegroundPicture = True

    dbgContractors.Columns(6).Width = 21 * Screen.TwipsPerPixelX
    dbgContractors.Columns(6).HeadingStyle.ForegroundPicture = dbgContractors.Styles("Document").ForegroundPicture
    dbgContractors.Columns(6).HeadingStyle.ForegroundPicturePosition = dbgContractors.Styles("Document").ForegroundPicturePosition
    dbgContractors.Columns(6).HeadingStyle.TransparentForegroundPicture = True
 
    
    'set contractors name and address columns
    sSql = "SELECT ContractorID, ContractorName,Address1,Address2,Address3,State,Country,PostCode " _
        & " FROM LU_MasterContractors " _
        & " ORDER BY ContractorName "
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    dbgContractors.Columns(0).ValueItems.Clear
    dbgContractors.Columns(0).ValueItems.Translate = True
    dbgContractors.Columns(1).ValueItems.Clear
    dbgContractors.Columns(1).ValueItems.Translate = True
    dbgContractors.Columns(4).ValueItems.Clear
    dbgContractors.Columns(4).ValueItems.Translate = True
    
    Set cItem = New TrueDBGrid80.ValueItem
    
    Do While Not rs.EOF
        cItem.DisplayValue = rs!contractorName
        cItem.value = rs!ContractorID
        dbgContractors.Columns(0).ValueItems.Add cItem
        sAddress = ""
        If Not IsNull(rs!Address1) Then sAddress = rs!Address1
        If Not IsNull(rs!Address2) Then sAddress = sAddress & " " & Trim(rs!Address2)
        If Not IsNull(rs!Address3) Then sAddress = sAddress & " " & Trim(rs!Address3)
        If Not IsNull(rs!State) Then sAddress = sAddress & " " & Trim(rs!State)
        If Not IsNull(rs!Country) Then sAddress = sAddress & " " & Trim(rs!Country)
        If Not IsNull(rs!PostCode) Then sAddress = sAddress & " " & Trim(rs!PostCode)
        cItem.DisplayValue = sAddress
        dbgContractors.Columns(4).ValueItems.Add cItem
        rs.MoveNext
    Loop
    
    rs.Close
    
    sSql = "SELECT ContractorTypeID, ContractorType " _
        & " FROM LU_ContractorTypes ORDER BY ContractorType"
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    Do While Not rs.EOF
        cItem.DisplayValue = rs!ContractorType
        cItem.value = rs!ContractorTypeID
        dbgContractors.Columns(1).ValueItems.Add cItem
        rs.MoveNext
    Loop
    
    rs.Close
    Set rs = Nothing
    
exit_sub:
   RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetGridColumns"
    Resume exit_sub

End Sub


Private Sub dbgContractors_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
Dim ColIndex As Integer, j As Integer
Dim RowsFetched As Integer, i As Long
Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler

    RowsFetched = 0
    
    For i = 0 To RowBuf.RowCount - 1
        'Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, OffSet + i)
    
        'If the next row is BOF or EOF, then stop fetching
        'and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        'Place the record data into the row buffer
        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.value(i, j) = GetUserData(Bookmark, ColIndex)
        Next j
    
        'Set the bookmark for the row
        RowBuf.Bookmark(i) = Bookmark
    
        'Increment the count of fetched rows
        RowsFetched = RowsFetched + 1
    Next i
    
    'Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
    'Set the approximate scroll bar position. Only
    'nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then
        ApproximatePosition = NewPosition
    End If
    
    dbgContractors.ApproxCount = MaxRow

exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".UnboundReadDataEx"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub

Private Sub Form_Activate()
    HandleEmptyGrid
End Sub


Private Sub Form_Load()
Dim sSql As String
Dim rs As ADODB.Recordset
Dim cItem As TrueDBGrid80.ValueItem
  
   FontFormControls Me
   
   On Error GoTo err_handler
   
   DataChanged = False
   
   SetupGridRecordSet
   
   'setup translation columns in grid
   SetGridColumns
   
   
   'setup read-write security
   btnAddNew.Enabled = bWriteOK And modMain.blnWriteWellMaint
   btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Contractors.RecordCount > 0
   
   'btnEdit.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Contractors.RecordCount > 0
   If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then
      btnEdit.Caption = "&View..."
   End If
   btnEdit.Enabled = rs_Contractors.RecordCount > 0
  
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
   Resume exit_sub
  
End Sub


Private Sub Form_Resize()
   cmdDiscuss.Left = btnOK.Left - cmdDiscuss.Width - (Screen.TwipsPerPixelX * 8)
   cmdDocs.Left = cmdDiscuss.Left - cmdDocs.Width - (Screen.TwipsPerPixelX * 8)
   cmdLessons.Left = cmdDocs.Left - cmdLessons.Width - (Screen.TwipsPerPixelX * 8)
   cmdExportToExcel.Left = cmdLessons.Left - cmdExportToExcel.Width - (Screen.TwipsPerPixelX * 8)
   
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not (rs_Contractors Is Nothing) Then
        If rs_Contractors.State <> adStateClosed Then
            rs_Contractors.Close
        End If
        Set rs_Contractors = Nothing
    End If
End Sub
